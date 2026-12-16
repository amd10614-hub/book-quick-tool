using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using System.Drawing;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

[assembly: AssemblyTitle("SG填表器")]
[assembly: AssemblyProduct("SG填表器")]
[assembly: AssemblyDescription("Excel 輔助工具:VMB 點位的篩選、填寫與整理")]
[assembly: AssemblyVersion("1.20.0.0")]
[assembly: AssemblyFileVersion("1.20.0.0")]
[assembly: AssemblyCompany("SG填表器")]
[assembly: AssemblyCopyright("SG填表器")]
[assembly: AssemblyTrademark("")]

// ===== 以晚期繫結 (late binding) 控制執行中的 Excel,不需要安裝任何元件 =====
static class Xl
{
    public static string Msg(Exception e)
    {
        while (e.InnerException != null) e = e.InnerException;
        return e.Message;
    }
}

// ===== 讀取工作表資料 (依標題名稱找欄位,忽略空白與大小寫) =====
class SheetData
{
    public int R0, C0, NR, NC, HR, TopHR, LastRow, LastCol;   // HR=最下面的標題列 (資料從下一列開始),TopHR=最上面的標題列
    public object[,] V;
    public string BookName = "";
    public Dictionary<string, int> Col = new Dictionary<string, int>();
    public const string PipeHeader = "Pipe Length(M)";   // 實際標題是一整格含換行的長文字,以關鍵字比對
    public List<int> PipeCols = new List<int>();         // 標題符合下列指定格式的管線長度欄

    // 只有標題「整格內容」等於下列其中一種,才視為管線長度欄 (空白、換行、大小寫不拘)
    static readonly string[] PipeForms = {
        "GC→VMB GC→VDB VDB→VMB VMB→VMB Stick→Tool Stick→R.B Stick→V.PPipe Length(M)",
        "VDB→VMB Stick→Tool Stick→R.B Stick→V.P Pipe Length (M)" };
    static readonly HashSet<string> PipeFormSet = MakePipeSet();
    static HashSet<string> MakePipeSet()
    {
        HashSet<string> set = new HashSet<string>();
        foreach (string f in PipeForms) set.Add(Norm(f));
        return set;
    }

    // 管線長度欄的代號:"Pipe Length(M)#k" 代表第 k 個管線長度欄
    public int ColOf(string header)
    {
        string pre = PipeHeader + "#";
        if (header.StartsWith(pre)) return PipeCols[int.Parse(header.Substring(pre.Length))];
        return Need(header);
    }

    public static string ShowName(string header)
    {
        int i = header.IndexOf('#');
        return i > 0 ? header.Substring(0, i) : header;
    }

    public static string Norm(string s)
    {
        if (s == null) return "";
        s = s.Replace("->", "→").Replace("➔", "→").Replace("➜", "→").Replace("→", "→");
        StringBuilder sb = new StringBuilder();
        foreach (char ch in s) if (!char.IsWhiteSpace(ch)) sb.Append(char.ToLowerInvariant(ch));
        return sb.ToString();
    }

    public static string Txt(object v)
    {
        if (v == null) return "";
        if (v is double)
        {
            double d = (double)v;
            if (d == Math.Floor(d) && Math.Abs(d) < 1e15) return ((long)d).ToString(CultureInfo.InvariantCulture);
            return d.ToString("R", CultureInfo.InvariantCulture);
        }
        return Convert.ToString(v, CultureInfo.InvariantCulture).Trim();
    }

    public string Cell(int row, int col) { if (col <= 0) return ""; return Txt(V[row - R0, col - C0]); }
    public int FindStick() { int c; return Find("VMBStick", out c) ? c : 0; }   // 沒有 Stick 欄 (單獨氣源點) 時回傳 0

    // 別名:不同 Excel 對同一個欄位可能有不同的標題
    static readonly Dictionary<string, string[]> Alias = new Dictionary<string, string[]>
    {
        { Norm("Source /Tool Code"), new string[] { "EQ Name", "Tool Code" } },
        { Norm("VMB Code"), new string[] { "Take off or VMB", "[VMB][Submain]Code" } },
        { Norm("VMBStick"), new string[] { "Stick" } },
        { Norm("CLOM"), new string[] { "Micap_id" } },
        { Norm("ODD Date"), new string[] { "ODD" } },
    };

    public bool Find(string header, out int c)
    {
        if (Col.TryGetValue(Norm(header), out c)) return true;
        string[] al;
        if (Alias.TryGetValue(Norm(header), out al))
            foreach (string a in al)
                if (Col.TryGetValue(Norm(a), out c)) return true;
        if (Norm(header) == Norm("VMB Code"))          // 標題被改過一點 (多了符號、換行、備註…) 時,用關鍵字找
            foreach (KeyValuePair<string, int> kv in Col)
                if (kv.Key.Contains("submain") || kv.Key.Contains("takeoffor") || (kv.Key.Contains("vmb") && kv.Key.Contains("code") && !kv.Key.Contains("stick"))) { c = kv.Value; return true; }
        c = 0;
        return false;
    }

    public int Need(string header)
    {
        int c;
        if (Find(header, out c)) return c;
        string[] al;
        string extra = Alias.TryGetValue(Norm(header), out al) ? " (或 " + string.Join("、", al) + ")" : "";
        throw new Exception("找不到欄位標題:" + header + extra);
    }

    public static string SheetKey()
    {
        if (!OfflineBook.Active) return "";
        return OfflineBook.Path + "|" + OfflineBook.Sheet + "|" + System.IO.File.GetLastWriteTimeUtc(OfflineBook.Path).Ticks;
    }

    // 資料來源:拖入的 Book xlsx (直接讀檔,不連 Excel)
    public static SheetData Load(object unused)
    {
        if (!OfflineBook.Active) throw new Exception("請先拖入 Book xlsx。");
        return OfflineBook.Get();
    }

    // 依標題列找出各欄位 (Excel 即時資料與離線讀檔共用)
    public static void ParseOffline(SheetData sd) { Parse(sd); }
    static void Parse(SheetData sd)
    {
        string[] keys = { "VMB Scada Status", "Tool Location", "VMB Area", "GAS Name", "Supply Status", "VMB Code", "VMBStick",
                          "Take off or VMB", "[VMB][Submain]Code", "Stick", "EQ Name", "Tool Code", "Source /Tool Code", "CLOM", "Micap_id" };
        HashSet<string> set = new HashSet<string>();
        foreach (string k in keys) set.Add(Norm(k));

        int best = -1, bestCnt = 0;
        for (int i = 0; i < Math.Min(sd.NR, 200); i++)
        {
            int cnt = 0;
            for (int j = 0; j < sd.NC; j++) if (set.Contains(Norm(Txt(sd.V[i, j])))) cnt++;
            if (cnt > bestCnt) { bestCnt = cnt; best = i; }
        }
        if (best < 0 || bestCnt < 2)
            throw new Exception("在目前工作表找不到標題列 (需要 VMB Code / Take off or VMB、VMBStick / Stick、Source /Tool Code / EQ Name 等欄位)。請先切換到資料所在的工作表。");

        for (int j = 0; j < sd.NC; j++)
        {
            string n = Norm(Txt(sd.V[best, j]));
            if (n.Length > 0 && !sd.Col.ContainsKey(n)) sd.Col[n] = sd.C0 + j;
        }
        // 兩層標題 (例如上層是群組標題、下層是子標題):相鄰列只要也有 2 個以上已知標題,就一併當成標題列
        int top = best, bottom = best;
        foreach (int rr in new int[] { best - 1, best + 1 })
        {
            if (rr < 0 || rr >= sd.NR) continue;
            int cnt2 = 0;
            for (int j = 0; j < sd.NC; j++) if (set.Contains(Norm(Txt(sd.V[rr, j])))) cnt2++;
            if (cnt2 < 2) continue;
            for (int j = 0; j < sd.NC; j++)
            {
                string n = Norm(Txt(sd.V[rr, j]));
                if (n.Length > 0 && !sd.Col.ContainsKey(n)) sd.Col[n] = sd.C0 + j;
            }
            if (rr < top) top = rr;
            if (rr > bottom) bottom = rr;
        }
        sd.HR = sd.R0 + bottom;
        sd.TopHR = sd.R0 + top;
        // 管線長度欄:標題整格內容必須是指定的兩種之一 (見 PipeForms),標題列及其上下一列都會找。
        string pipeKey = Norm(PipeHeader);
        foreach (int rr in new int[] { best, best - 1, best + 1 })
        {
            if (rr < 0 || rr >= sd.NR) continue;
            for (int j = 0; j < sd.NC; j++)
            {
                string n = Norm(Txt(sd.V[rr, j]));
                if (PipeFormSet.Contains(n) && !sd.PipeCols.Contains(sd.C0 + j))
                    sd.PipeCols.Add(sd.C0 + j);
            }
        }
        sd.PipeCols.Sort();
        if (sd.PipeCols.Count > 0) sd.Col[pipeKey] = sd.PipeCols[0];
        sd.LastRow = sd.R0 + sd.NR - 1;
        sd.LastCol = sd.C0 + sd.NC - 1;
    }
}

// ===== 離線模式:不連 Excel,直接讀 Book 的 xlsx 檔 =====
static class OfflineBook
{
    public static string Path = "", Sheet = "";
    static SheetData cache; static DateTime cacheTime; static string cachePath = "";
    public static bool Active { get { return Path.Length > 0 && System.IO.File.Exists(Path); } }

    public static SheetData Get()
    {
        DateTime t = System.IO.File.GetLastWriteTimeUtc(Path);
        if (cache != null && cachePath == Path + "|" + Sheet && cacheTime == t) return cache;
        SheetData sd = new SheetData();
        sd.BookName = System.IO.Path.GetFileName(Path);
        XlsxGrid.Read(Path, Sheet, sd);
        SheetData.ParseOffline(sd);
        cache = sd; cacheTime = t; cachePath = Path + "|" + Sheet;
        return sd;
    }
    public static void Reset() { cache = null; }
}


// ===== 直接改 Book 的 xlsx 檔 (不連 Excel):只改指定儲存格,其餘內容原封不動 =====
static class BookDoc
{
    static Dictionary<long, object> edits = new Dictionary<long, object>();     // key = 列 * 100000 + 欄;值 null = 清空
    static string backedUp = "";
    public static int Count { get { return edits.Count; } }
    public static void Set(int row, int col, object v) { edits[(long)row * 100000 + col] = v; }
    public static void Clear(int row, int col) { edits[(long)row * 100000 + col] = null; }
    public static void Discard() { edits.Clear(); red.Clear(); }
    static HashSet<long> red = new HashSet<long>();                // 這些儲存格寫入時要用紅字 (例:A3 / A3-2 Book 的機台碼)
    public static void SetRed(int row, int col) { red.Add((long)row * 100000 + col); }

    // 複製一個儲存格樣式,字色改成紅色 (只動 styles.xml 最後面新增一個字型和一個樣式,原本的都不動)
    class RedStyler
    {
        public string Xml; public bool Changed;
        Dictionary<int, int> map = new Dictionary<int, int>();
        List<string> fonts = new List<string>(), xfs = new List<string>();
        int fontsBase, xfsBase;
        Dictionary<int, int> fontMap = new Dictionary<int, int>();
        List<string> newFonts = new List<string>(), newXfs = new List<string>();
        public RedStyler(string xml)
        {
            Xml = xml;
            Match mf = Regex.Match(xml, "<fonts[^>]*>(.*?)</fonts>", RegexOptions.Singleline);
            foreach (Match m in Regex.Matches(mf.Groups[1].Value, "<font\\s*/>|<font>.*?</font>", RegexOptions.Singleline)) fonts.Add(m.Value);
            Match mx = Regex.Match(xml, "<cellXfs[^>]*>(.*?)</cellXfs>", RegexOptions.Singleline);
            foreach (Match m in Regex.Matches(mx.Groups[1].Value, "<xf\\s[^>]*?(?:/>|>.*?</xf>)", RegexOptions.Singleline)) xfs.Add(m.Value);
            fontsBase = fonts.Count; xfsBase = xfs.Count;
        }
        public int Red(int xf)
        {
            int r; if (map.TryGetValue(xf, out r)) return r;
            if (xf < 0 || xf >= xfsBase) return xf;
            string x = xfs[xf];
            Match mfi = Regex.Match(x, "fontId=\"(\\d+)\"");
            int fi = mfi.Success ? int.Parse(mfi.Groups[1].Value) : 0;
            int nfi;
            if (!fontMap.TryGetValue(fi, out nfi))
            {
                string f = fi < fonts.Count ? fonts[fi] : "<font><sz val=\"10\"/></font>";
                if (f.StartsWith("<font/>") || f.StartsWith("<font />")) f = "<font></font>";
                f = Regex.Replace(f, "<color[^>]*/>", "");
                if (Regex.IsMatch(f, "<sz[^>]*/>")) f = Regex.Replace(f, "(<sz[^>]*/>)", "$1<color rgb=\"FFFF0000\"/>", RegexOptions.None);
                else f = f.Replace("<font>", "<font><color rgb=\"FFFF0000\"/>");
                nfi = fontsBase + newFonts.Count; newFonts.Add(f); fontMap[fi] = nfi;
            }
            string nx = mfi.Success ? Regex.Replace(x, "fontId=\"\\d+\"", "fontId=\"" + nfi + "\"") : x.Replace("<xf ", "<xf fontId=\"" + nfi + "\" ");
            if (!Regex.IsMatch(nx.Substring(0, nx.IndexOf('>') + 1), "applyFont=")) nx = nx.Replace("<xf ", "<xf applyFont=\"1\" ");
            r = xfsBase + newXfs.Count; newXfs.Add(nx); map[xf] = r; Changed = true;
            return r;
        }
        public string Build()
        {
            string x = Xml;
            if (newFonts.Count > 0)
            {
                x = Regex.Replace(x, "<fonts([^>]*?)count=\"\\d+\"", "<fonts$1count=\"" + (fontsBase + newFonts.Count) + "\"", RegexOptions.None);
                x = x.Replace("</fonts>", string.Join("", newFonts.ToArray()) + "</fonts>");
            }
            if (newXfs.Count > 0)
            {
                x = Regex.Replace(x, "<cellXfs([^>]*?)count=\"\\d+\"", "<cellXfs$1count=\"" + (xfsBase + newXfs.Count) + "\"", RegexOptions.None);
                x = x.Replace("</cellXfs>", string.Join("", newXfs.ToArray()) + "</cellXfs>");
            }
            return x;
        }
    }
    static RedStyler styler;
    static HashSet<long> redNow;

    static string ColName(int n) { string s = ""; while (n > 0) { int m = (n - 1) % 26; s = (char)('A' + m) + s; n = (n - 1) / 26; } return s; }

    // 日期格式的儲存格樣式 (cellXfs 索引)
    static HashSet<int> DateStyles(Dictionary<string, byte[]> z, out HashSet<int> textStyles)
    {
        HashSet<int> date = new HashSet<int>(); textStyles = new HashSet<int>();
        if (!z.ContainsKey("xl/styles.xml")) return date;
        System.Xml.XmlDocument d = SgForm.Xml(z["xl/styles.xml"]);
        Dictionary<int, string> custom = new Dictionary<int, string>();
        foreach (System.Xml.XmlNode n in d.GetElementsByTagName("numFmt"))
        {
            System.Xml.XmlElement e = (System.Xml.XmlElement)n; int id;
            if (int.TryParse(e.GetAttribute("numFmtId"), out id)) custom[id] = e.GetAttribute("formatCode");
        }
        System.Xml.XmlNode xfs = null;
        foreach (System.Xml.XmlNode n in d.GetElementsByTagName("cellXfs")) xfs = n;
        if (xfs == null) return date;
        int idx = 0;
        foreach (System.Xml.XmlNode n in xfs.ChildNodes)
        {
            System.Xml.XmlElement e = n as System.Xml.XmlElement; if (e == null) continue;
            int nf; int.TryParse(e.GetAttribute("numFmtId"), out nf);
            bool isDate = (nf >= 14 && nf <= 22) || (nf >= 27 && nf <= 36) || (nf >= 45 && nf <= 47) || (nf >= 50 && nf <= 58);
            string code;
            if (custom.TryGetValue(nf, out code)) { string c2 = Regex.Replace(code, "\"[^\"]*\"|\\[[^\\]]*\\]", ""); isDate = Regex.IsMatch(c2, "[ymd]", RegexOptions.IgnoreCase); }
            if (isDate) date.Add(idx);
            if (nf == 49) textStyles.Add(idx);
            idx++;
        }
        return date;
    }

    static string Esc(string s) { return s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;"); }

    static string NewCell(string addr, string style, object v, bool dateStyle, bool textStyle)
    {
        string sa = style.Length > 0 ? " s=\"" + style + "\"" : "";
        if (v == null) return "<c r=\"" + addr + "\"" + sa + "/>";
        if (v is double) return "<c r=\"" + addr + "\"" + sa + "><v>" + ((double)v).ToString("R", CultureInfo.InvariantCulture) + "</v></c>";
        string t = Convert.ToString(v, CultureInfo.InvariantCulture);
        if (t.Length == 0) return "<c r=\"" + addr + "\"" + sa + "/>";
        DateTime dt; double num;
        if (dateStyle && DateTime.TryParseExact(t, new string[] { "yyyy/M/d", "yyyy-M-d", "yyyy/MM/dd", "yyyy-MM-dd" }, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
            return "<c r=\"" + addr + "\"" + sa + "><v>" + ((dt - new DateTime(1899, 12, 30)).TotalDays).ToString("R", CultureInfo.InvariantCulture) + "</v></c>";
        if (!textStyle && Regex.IsMatch(t, @"^-?\d+(\.\d+)?$") && t.Length < 15 && double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out num))
            return "<c r=\"" + addr + "\"" + sa + "><v>" + t + "</v></c>";
        return "<c r=\"" + addr + "\"" + sa + " t=\"inlineStr\"><is><t xml:space=\"preserve\">" + Esc(t) + "</t></is></c>";
    }

    // 在一列的 XML 裡改 (或新增) 一個儲存格;遇到有公式的儲存格就不改,回傳 false
    static bool EditRow(ref string rowXml, int row, int col, object v, HashSet<int> dateSt, HashSet<int> textSt, out string err)
    {
        err = "";
        string addr = ColName(col) + row;
        int openEnd = rowXml.IndexOf('>');
        bool selfClose = rowXml[openEnd - 1] == '/';
        string head, body, tail;
        if (selfClose) { head = rowXml.Substring(0, openEnd - 1) + ">"; body = ""; tail = "</row>"; }
        else { head = rowXml.Substring(0, openEnd + 1); int ce = rowXml.LastIndexOf("</row>"); body = rowXml.Substring(openEnd + 1, ce - openEnd - 1); tail = "</row>"; }
        int pos = 0, insertAt = body.Length; int foundS = -1, foundE = -1;
        while (true)
        {
            int cs = body.IndexOf("<c ", pos, StringComparison.Ordinal);
            if (cs < 0) break;
            int ae = body.IndexOf('>', cs);
            string tag = body.Substring(cs, ae - cs + 1);
            Match mr = Regex.Match(tag, "\\sr=\"([A-Z]+)(\\d+)\"");
            int cc = 0; if (mr.Success) foreach (char ch in mr.Groups[1].Value) cc = cc * 26 + (ch - 'A' + 1);
            int ce2 = tag.EndsWith("/>") ? ae + 1 : body.IndexOf("</c>", ae, StringComparison.Ordinal) + 4;
            if (cc == col) { foundS = cs; foundE = ce2; break; }
            if (cc > col) { insertAt = cs; break; }
            pos = ce2;
        }
        string style = "";
        if (foundS >= 0)
        {
            string old = body.Substring(foundS, foundE - foundS);
            if (old.Contains("<f>") || old.Contains("<f ")) { err = "儲存格 " + addr + " 有公式,不能直接改"; return false; }
            Match ms = Regex.Match(old.Substring(0, old.IndexOf('>') + 1), "\\ss=\"(\\d+)\"");
            if (ms.Success) style = ms.Groups[1].Value;
        }
        else
        {
            // 新儲存格沿用該列的樣式:取該列同欄左右鄰居沒有意義,保持無樣式
            Match mrs = Regex.Match(head, "\\ss=\"(\\d+)\"\\scustomFormat=\"1\"");
            if (mrs.Success) style = mrs.Groups[1].Value;
        }
        int si; int.TryParse(style, out si);
        if (v != null && styler != null && redNow != null && redNow.Contains((long)row * 100000 + col)) { si = styler.Red(style.Length > 0 ? si : 0); style = si.ToString(); }
        string nc = NewCell(addr, style, v, style.Length > 0 && dateSt.Contains(si), style.Length > 0 && textSt.Contains(si));
        if (foundS >= 0) body = body.Substring(0, foundS) + nc + body.Substring(foundE);
        else body = body.Substring(0, insertAt) + nc + body.Substring(insertAt);
        rowXml = head + body + tail;
        return true;
    }

    // 寫入所有暫存的修改 (Book 在 Excel 開著時檔案被鎖住,會回傳錯誤訊息)
    public static string Commit(string path, string sheet)
    {
        if (edits.Count == 0) return "";
        string err = "";
        try
        {
            // 每次寫入前都另存一份備份:放在 Book 同資料夾的「SG填表器 備份」,檔名帶時間,只保留最近 30 份
            {
                string bdir = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(path), "SG填表器 備份");
                System.IO.Directory.CreateDirectory(bdir);
                string stem = System.IO.Path.GetFileNameWithoutExtension(path);
                string bak = System.IO.Path.Combine(bdir, stem + "_" + DateTime.Now.ToString("yyyyMMdd_HHmmss_fff") + System.IO.Path.GetExtension(path));
                System.IO.File.Copy(path, bak, true);
                System.IO.File.SetAttributes(bak, System.IO.FileAttributes.Normal);
                try
                {
                    string[] old = System.IO.Directory.GetFiles(bdir, stem + "_*" + System.IO.Path.GetExtension(path));
                    Array.Sort(old, StringComparer.Ordinal);
                    for (int i = 0; i < old.Length - 30; i++) { System.IO.File.SetAttributes(old[i], System.IO.FileAttributes.Normal); System.IO.File.Delete(old[i]); }
                }
                catch (Exception) { }
            }
            Dictionary<string, byte[]> z = SgForm.ReadZip(path);
            string sp = SgForm.SheetPathOf(z, sheet);
            string xml = Encoding.UTF8.GetString(z[sp]);
            HashSet<int> textSt; HashSet<int> dateSt = DateStyles(z, out textSt);
            styler = null; redNow = null;
            if (red.Count > 0 && z.ContainsKey("xl/styles.xml")) { styler = new RedStyler(Encoding.UTF8.GetString(z["xl/styles.xml"])); redNow = new HashSet<long>(red); }
            int sdStart = xml.IndexOf("<sheetData");
            int sdEnd = xml.IndexOf("</sheetData>");
            if (sdStart < 0 || sdEnd < 0) throw new Exception("工作表格式不符。");
            // 依列分組
            SortedDictionary<int, List<KeyValuePair<int, object>>> byRow = new SortedDictionary<int, List<KeyValuePair<int, object>>>();
            foreach (KeyValuePair<long, object> kv in edits)
            {
                int r = (int)(kv.Key / 100000), c = (int)(kv.Key % 100000);
                if (!byRow.ContainsKey(r)) byRow[r] = new List<KeyValuePair<int, object>>();
                byRow[r].Add(new KeyValuePair<int, object>(c, kv.Value));
            }
            StringBuilder o = new StringBuilder(xml.Length + 4096);
            int cur = 0;
            foreach (KeyValuePair<int, List<KeyValuePair<int, object>>> br in byRow)
            {
                int r = br.Key;
                string key = "<row r=\"" + r + "\"";
                int rs = sdStart;
                int found = -1;
                while (true)
                {
                    int i = xml.IndexOf(key, rs, StringComparison.Ordinal);
                    if (i < 0 || i > sdEnd) break;
                    char nx = xml[i + key.Length];
                    if (nx == ' ' || nx == '>' || nx == '/') { found = i; break; }
                    rs = i + 1;
                }
                string rowXml; int rowEnd;
                if (found >= 0)
                {
                    int ae = xml.IndexOf('>', found);
                    rowEnd = xml[ae - 1] == '/' ? ae + 1 : xml.IndexOf("</row>", ae, StringComparison.Ordinal) + 6;
                    rowXml = xml.Substring(found, rowEnd - found);
                }
                else
                {
                    // 這一列不存在:插在第一個比它大的列前面
                    int ins = sdEnd;
                    for (int k = r + 1; k <= r + 200; k++)
                    {
                        string k2 = "<row r=\"" + k + "\"";
                        int i = xml.IndexOf(k2, sdStart, StringComparison.Ordinal);
                        if (i >= 0 && i < sdEnd) { ins = i; break; }
                    }
                    found = ins; rowEnd = ins;
                    rowXml = "<row r=\"" + r + "\"/>";
                }
                if (found < cur) throw new Exception("內部錯誤:列順序不正確。");
                foreach (KeyValuePair<int, object> ce in br.Value)
                {
                    string e1;
                    if (!EditRow(ref rowXml, r, ce.Key, ce.Value, dateSt, textSt, out e1)) throw new Exception(e1);
                }
                o.Append(xml, cur, found - cur);
                o.Append(rowXml);
                cur = rowEnd;
            }
            o.Append(xml, cur, xml.Length - cur);
            Dictionary<string, byte[]> parts = new Dictionary<string, byte[]>();
            parts[sp] = new UTF8Encoding(false).GetBytes(o.ToString());
            if (styler != null && styler.Changed) parts["xl/styles.xml"] = new UTF8Encoding(false).GetBytes(styler.Build());
            SgForm.PatchParts(path, parts);
            OfflineBook.Reset();
            edits.Clear(); red.Clear();
            styler = null; redNow = null;
        }
        catch (System.IO.IOException ex) { err = "寫不進 Book 檔,可能還在 Excel 開著。請先在 Excel 關閉這份 Book,再按一次。(" + ex.Message + ")"; }
        catch (UnauthorizedAccessException ex) { err = "沒有權限寫入 Book 檔,請確認檔案沒有被 Excel 開著、也不是唯讀。(" + ex.Message + ")"; }
        catch (Exception ex) { err = "寫入 Book 失敗:" + ex.Message; }
        return err;
    }
}

// ===== 讀 Book 的儲存格樣式 (填色、字色、粗體、欄寬、列高),輸出圖片時還原成和 Excel 一樣的顏色 =====
class CellFmt { public Color? Fill; public Color Fore = Color.Black; public bool Bold, Italic, IsDate; public int Align; public bool Wrap; public string Name = "Microsoft JhengHei UI"; public float Size = 10f; }
class BookStyle
{
    public Dictionary<long, CellFmt> Cells = new Dictionary<long, CellFmt>();
    public Dictionary<int, int> ColW = new Dictionary<int, int>();       // 欄 → 像素寬
    public HashSet<int> HiddenCols = new HashSet<int>();
    public Dictionary<int, int> RowH = new Dictionary<int, int>();
    public int DefColW = 64, DefRowH = 20;
    public static List<CellFmt> LastXfs = new List<CellFmt>();

    // 某一欄每個儲存格的字色是不是紅色 (只看儲存格本身的字色,不含條件式格式);回傳 列 -> 是否紅字。只掃一次工作表,幾千列也很快。
    public static Dictionary<int, bool> RedRows(string path, string sheet, int col)
    {
        Dictionary<int, bool> res = new Dictionary<int, bool>();
        Read(path, sheet, new List<int>());
        List<CellFmt> xfs = LastXfs;
        Dictionary<string, byte[]> z = SgForm.ReadZip(path);
        string xml = Encoding.UTF8.GetString(z[SgForm.SheetPathOf(z, sheet)]);
        string cn = ""; int n = col; while (n > 0) { int m = (n - 1) % 26; cn = (char)('A' + m) + cn; n = (n - 1) / 26; }
        foreach (Match m in Regex.Matches(xml, "<c r=\"" + cn + "(\\d+)\"[^>]*?\\ss=\"(\\d+)\""))
        {
            int row = int.Parse(m.Groups[1].Value), si = int.Parse(m.Groups[2].Value);
            if (si < xfs.Count) { Color f = xfs[si].Fore; res[row] = f.R >= 0xB0 && f.G <= 0x70 && f.B <= 0x70; }
        }
        return res;
    }
    public HashSet<int> HiddenRows = new HashSet<int>();

    static readonly string[] Indexed = ("000000,FFFFFF,FF0000,00FF00,0000FF,FFFF00,FF00FF,00FFFF,000000,FFFFFF,FF0000,00FF00,0000FF,FFFF00,FF00FF,00FFFF,"
        + "800000,008000,000080,808000,800080,008080,C0C0C0,808080,9999FF,993366,FFFFCC,CCFFFF,660066,FF8080,0066CC,CCCCFF,"
        + "000080,FF00FF,FFFF00,00FFFF,800080,800000,008080,0000FF,00CCFF,CCFFFF,CCFFCC,FFFF99,99CCFF,FF99CC,CC99FF,FFCC99,"
        + "3366FF,33CCCC,99CC00,FFCC00,FF9900,FF6600,666699,969696,003366,339966,003300,333300,993300,993366,333399,333333").Split(',');

    static Color Hex(string h) { return Color.FromArgb(Convert.ToInt32(h.Substring(0, 2), 16), Convert.ToInt32(h.Substring(2, 2), 16), Convert.ToInt32(h.Substring(4, 2), 16)); }

    static Color Tint(Color c, double t)
    {
        if (Math.Abs(t) < 0.0001) return c;
        double h = c.GetHue(), sat = c.GetSaturation(), l = c.GetBrightness();
        l = t < 0 ? l * (1 + t) : l * (1 - t) + (1 - (1 - t));
        return FromHsl(h, sat, Math.Max(0, Math.Min(1, l)));
    }
    static Color FromHsl(double h, double s, double l)
    {
        double c = (1 - Math.Abs(2 * l - 1)) * s, x = c * (1 - Math.Abs((h / 60) % 2 - 1)), m = l - c / 2, r = 0, g = 0, b = 0;
        if (h < 60) { r = c; g = x; } else if (h < 120) { r = x; g = c; } else if (h < 180) { g = c; b = x; }
        else if (h < 240) { g = x; b = c; } else if (h < 300) { r = x; b = c; } else { r = c; b = x; }
        return Color.FromArgb((int)Math.Round((r + m) * 255), (int)Math.Round((g + m) * 255), (int)Math.Round((b + m) * 255));
    }

    static List<Color> ThemeColors(Dictionary<string, byte[]> z)
    {
        List<Color> l = new List<Color>();
        string key = null;
        foreach (string k in z.Keys) if (k.StartsWith("xl/theme/theme") && k.EndsWith(".xml")) { key = k; break; }
        if (key == null) return l;
        System.Xml.XmlDocument d = SgForm.Xml(z[key]);
        System.Xml.XmlNode scheme = null;
        foreach (System.Xml.XmlNode n in d.GetElementsByTagName("*")) if (n.LocalName == "clrScheme") scheme = n;
        if (scheme == null) return l;
        foreach (System.Xml.XmlNode n in scheme.ChildNodes)
        {
            System.Xml.XmlElement e = n.FirstChild as System.Xml.XmlElement; if (e == null) { l.Add(Color.Black); continue; }
            string v = e.GetAttribute("val"); if (e.LocalName == "sysClr") v = e.GetAttribute("lastClr");
            try { l.Add(Hex(v)); } catch (Exception) { l.Add(Color.Black); }
        }
        return l;     // 順序:dk1, lt1, dk2, lt2, accent1~6, hlink, folHlink
    }

    static Color? ColorOf(System.Xml.XmlElement e, List<Color> theme)
    {
        if (e == null) return null;
        string rgb = e.GetAttribute("rgb"), th = e.GetAttribute("theme"), ix = e.GetAttribute("indexed"), tn = e.GetAttribute("tint");
        double tint = 0; if (tn.Length > 0) double.TryParse(tn, NumberStyles.Float, CultureInfo.InvariantCulture, out tint);
        try
        {
            if (rgb.Length == 8) return Hex(rgb.Substring(2));
            if (th.Length > 0)
            {
                int t = int.Parse(th); int map = t == 0 ? 1 : t == 1 ? 0 : t == 2 ? 3 : t == 3 ? 2 : t;
                if (map < theme.Count) return Tint(theme[map], tint);
            }
            if (ix.Length > 0) { int i = int.Parse(ix); if (i == 64) return Color.Black; if (i == 65) return Color.White; if (i >= 0 && i < Indexed.Length) return Hex(Indexed[i]); }
        }
        catch (Exception) { }
        return null;
    }

    public static BookStyle Read(string path, string sheet, List<int> rows)
    {
        BookStyle bs = new BookStyle();
        Dictionary<string, byte[]> z = SgForm.ReadZip(path);
        List<Color> theme = ThemeColors(z);
        // 樣式表
        List<CellFmt> xfs = new List<CellFmt>();
        System.Xml.XmlDocument st = SgForm.Xml(z["xl/styles.xml"]);
        Dictionary<int, string> custom = new Dictionary<int, string>();
        foreach (System.Xml.XmlNode n in st.GetElementsByTagName("numFmt")) { System.Xml.XmlElement e = (System.Xml.XmlElement)n; int id; if (int.TryParse(e.GetAttribute("numFmtId"), out id)) custom[id] = e.GetAttribute("formatCode"); }
        List<bool[]> fonts = new List<bool[]>(); List<Color> fontCol = new List<Color>(); List<string> fontName = new List<string>(); List<float> fontSz = new List<float>();
        System.Xml.XmlNode fontsN = null, fillsN = null, xfN = null;
        foreach (System.Xml.XmlNode n in st.GetElementsByTagName("fonts")) fontsN = n;
        foreach (System.Xml.XmlNode n in st.GetElementsByTagName("fills")) fillsN = n;
        foreach (System.Xml.XmlNode n in st.GetElementsByTagName("cellXfs")) xfN = n;
        if (fontsN != null)
            foreach (System.Xml.XmlNode f in fontsN.ChildNodes)
            {
                bool b = false, it = false; Color? col = null; string fname = "Microsoft JhengHei UI"; float fsz = 10f;
                foreach (System.Xml.XmlNode c in f.ChildNodes)
                {
                    System.Xml.XmlElement e = c as System.Xml.XmlElement; if (e == null) continue;
                    if (e.LocalName == "b") b = e.GetAttribute("val") != "0";
                    else if (e.LocalName == "i") it = e.GetAttribute("val") != "0";
                    else if (e.LocalName == "color") col = ColorOf(e, theme);
                    else if (e.LocalName == "name" && e.GetAttribute("val").Length > 0) fname = e.GetAttribute("val");
                    else if (e.LocalName == "sz") { float z0; if (float.TryParse(e.GetAttribute("val"), NumberStyles.Float, CultureInfo.InvariantCulture, out z0) && z0 > 0) fsz = z0; }
                }
                fonts.Add(new bool[] { b, it }); fontCol.Add(col ?? Color.Black); fontName.Add(fname); fontSz.Add(fsz);
            }
        string defFontName = fontName.Count > 0 ? fontName[0] : "";
        List<Color?> fills = new List<Color?>();
        if (fillsN != null)
            foreach (System.Xml.XmlNode f in fillsN.ChildNodes)
            {
                Color? col = null;
                foreach (System.Xml.XmlNode pf in f.ChildNodes)
                {
                    System.Xml.XmlElement pe = pf as System.Xml.XmlElement; if (pe == null || pe.LocalName != "patternFill") continue;
                    if (pe.GetAttribute("patternType") == "solid")
                        foreach (System.Xml.XmlNode fg in pe.ChildNodes) { System.Xml.XmlElement fe = fg as System.Xml.XmlElement; if (fe != null && fe.LocalName == "fgColor") col = ColorOf(fe, theme); }
                }
                fills.Add(col);
            }
        if (xfN != null)
            foreach (System.Xml.XmlNode n in xfN.ChildNodes)
            {
                System.Xml.XmlElement e = n as System.Xml.XmlElement; if (e == null) continue;
                CellFmt cf = new CellFmt(); int fi, fl, nf;
                int.TryParse(e.GetAttribute("fontId"), out fi); int.TryParse(e.GetAttribute("fillId"), out fl); int.TryParse(e.GetAttribute("numFmtId"), out nf);
                if (fi >= 0 && fi < fonts.Count) { cf.Bold = fonts[fi][0]; cf.Italic = fonts[fi][1]; cf.Fore = fontCol[fi]; cf.Name = fontName[fi]; cf.Size = fontSz[fi]; }
                if (fl >= 0 && fl < fills.Count) cf.Fill = fills[fl];
                bool isDate = (nf >= 14 && nf <= 22) || (nf >= 27 && nf <= 36) || (nf >= 45 && nf <= 47) || (nf >= 50 && nf <= 58);
                string code; if (custom.TryGetValue(nf, out code)) isDate = Regex.IsMatch(Regex.Replace(code, "\"[^\"]*\"|\\[[^\\]]*\\]", ""), "[ymd]", RegexOptions.IgnoreCase);
                cf.IsDate = isDate;
                foreach (System.Xml.XmlNode a in e.ChildNodes) { System.Xml.XmlElement ae = a as System.Xml.XmlElement; if (ae != null && ae.LocalName == "alignment") { string h = ae.GetAttribute("horizontal"); cf.Align = h == "center" ? 1 : h == "right" ? 2 : 0; cf.Wrap = ae.GetAttribute("wrapText") == "1" || ae.GetAttribute("wrapText") == "true"; } }
                xfs.Add(cf);
            }
        LastXfs = xfs;
        // 工作表:欄寬、列高、儲存格樣式
        string xml = Encoding.UTF8.GetString(z[SgForm.SheetPathOf(z, sheet)]);
        int mdw = (defFontName.IndexOf("Calibri", StringComparison.OrdinalIgnoreCase) >= 0 || defFontName.IndexOf("Arial", StringComparison.OrdinalIgnoreCase) >= 0) ? 7 : 8;   // 預設字型的數字寬度 (像素):欄寬單位換成像素用
        Match mf = Regex.Match(xml, "<sheetFormatPr[^>]*?defaultColWidth=\"([\\d.]+)\""); double dcw;
        if (mf.Success && double.TryParse(mf.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out dcw)) bs.DefColW = (int)Math.Truncate(dcw * mdw + 5);
        else bs.DefColW = 8 * mdw + 5;
        Match mr = Regex.Match(xml, "<sheetFormatPr[^>]*?defaultRowHeight=\"([\\d.]+)\""); double drh;
        if (mr.Success && double.TryParse(mr.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out drh)) bs.DefRowH = (int)Math.Round(drh * 4 / 3);
        int cols = xml.IndexOf("<cols>");
        if (cols >= 0)
        {
            int ce = xml.IndexOf("</cols>", cols);
            foreach (Match m in Regex.Matches(xml.Substring(cols, ce - cols), "<col [^>]*>"))
            {
                string t = m.Value; int mn = 0, mx = 0; double w = 8.43;
                Match a; a = Regex.Match(t, "min=\"(\\d+)\""); if (a.Success) mn = int.Parse(a.Groups[1].Value);
                a = Regex.Match(t, "max=\"(\\d+)\""); if (a.Success) mx = int.Parse(a.Groups[1].Value);
                a = Regex.Match(t, "width=\"([\\d.]+)\""); if (a.Success) double.TryParse(a.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out w);
                bool hid = t.Contains("hidden=\"1\"");
                for (int c = mn; c <= Math.Min(mx, mn + 200); c++) { bs.ColW[c] = (int)Math.Truncate((256 * w + Math.Truncate(128.0 / mdw)) / 256 * mdw); if (hid) bs.HiddenCols.Add(c); }
            }
        }
        int sd0 = xml.IndexOf("<sheetData");
        foreach (int r in rows)
        {
            string key = "<row r=\"" + r + "\"";
            int i = xml.IndexOf(key, sd0, StringComparison.Ordinal);
            if (i < 0) continue;
            int ae2 = xml.IndexOf('>', i);
            string head = xml.Substring(i, ae2 - i + 1);
            Match mh = Regex.Match(head, "\\sht=\"([\\d.]+)\""); double ht;
            if (mh.Success && double.TryParse(mh.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out ht)) bs.RowH[r] = (int)Math.Round(ht * 4 / 3);
            if (head.Contains("hidden=\"1\"")) bs.HiddenRows.Add(r);
            if (head.EndsWith("/>")) continue;
            int re = xml.IndexOf("</row>", ae2, StringComparison.Ordinal);
            string body = xml.Substring(ae2 + 1, re - ae2 - 1);
            foreach (Match mc in Regex.Matches(body, "<c r=\"([A-Z]+)\\d+\"([^>]*?)/?>"))
            {
                int col = 0; foreach (char ch in mc.Groups[1].Value) col = col * 26 + (ch - 'A' + 1);
                Match ms = Regex.Match(mc.Groups[2].Value, "\\ss=\"(\\d+)\""); int si;
                if (ms.Success && int.TryParse(ms.Groups[1].Value, out si) && si < xfs.Count) bs.Cells[(long)r * 100000 + col] = xfs[si];
            }
        }
        return bs;
    }
}

static class XlsxGrid
{
    // 讀出指定分頁的所有儲存格 (數字轉 double、文字轉 string,和 Excel 的 Value2 一樣),填進 SheetData.V
    public static void Read(string path, string sheetName, SheetData sd)
    {
        Dictionary<string, byte[]> z = SgForm.ReadZip(path);
        List<string> ss = new List<string>();
        if (z.ContainsKey("xl/sharedStrings.xml"))
            using (System.Xml.XmlReader xr = System.Xml.XmlReader.Create(new System.IO.MemoryStream(z["xl/sharedStrings.xml"])))
            {
                StringBuilder sb = null; bool adv = false;
                while (adv || xr.Read())
                {
                    adv = false;
                    if (xr.NodeType == System.Xml.XmlNodeType.Element && xr.LocalName == "si") { if (xr.IsEmptyElement) ss.Add(""); else sb = new StringBuilder(); }
                    else if (xr.NodeType == System.Xml.XmlNodeType.Element && xr.LocalName == "rPh") { xr.Skip(); adv = true; }
                    else if (xr.NodeType == System.Xml.XmlNodeType.Element && xr.LocalName == "t" && sb != null) { if (!xr.IsEmptyElement) { sb.Append(xr.ReadElementContentAsString()); adv = true; } }
                    else if (xr.NodeType == System.Xml.XmlNodeType.EndElement && xr.LocalName == "si" && sb != null) { ss.Add(sb.ToString()); sb = null; }
                }
            }
        string sp = SgForm.SheetPathOf(z, sheetName);
        if (!z.ContainsKey(sp)) throw new Exception("找不到分頁「" + sheetName + "」。");
        List<int[]> pos = new List<int[]>(); List<object> vals = new List<object>();
        int minR = int.MaxValue, minC = int.MaxValue, maxR = 0, maxC = 0;
        using (System.Xml.XmlReader xr = System.Xml.XmlReader.Create(new System.IO.MemoryStream(z[sp])))
        {
            bool more = xr.Read();
            while (more)
            {
                if (xr.NodeType == System.Xml.XmlNodeType.Element && xr.LocalName == "c")
                {
                    string r = xr.GetAttribute("r") ?? "", t = xr.GetAttribute("t") ?? "";
                    int i = 0; while (i < r.Length && char.IsLetter(r[i])) i++;
                    int col = SgForm.ColNum(r.Substring(0, i)), rowNo; int.TryParse(r.Substring(i), out rowNo);
                    string v = null;
                    if (!xr.IsEmptyElement)
                        using (System.Xml.XmlReader sub = xr.ReadSubtree())
                        {
                            bool adv = false; sub.Read();
                            while (adv || sub.Read())
                            {
                                adv = false;
                                if (sub.NodeType == System.Xml.XmlNodeType.Element && (sub.LocalName == "v" || sub.LocalName == "t")) { v = (v ?? "") + sub.ReadElementContentAsString(); adv = true; }
                            }
                        }
                    more = xr.Read();
                    if (v == null || rowNo <= 0 || col <= 0) continue;
                    object val;
                    if (t == "s") { int si; val = int.TryParse(v, out si) && si >= 0 && si < ss.Count ? ss[si] : ""; }
                    else if (t == "str" || t == "inlineStr" || t == "e") val = v;
                    else if (t == "b") val = v == "1" ? (object)true : false;
                    else { double d; val = double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out d) ? (object)d : v; }
                    if (val is string && ((string)val).Length == 0) continue;
                    pos.Add(new int[] { rowNo, col }); vals.Add(val);
                    if (rowNo < minR) minR = rowNo; if (rowNo > maxR) maxR = rowNo;
                    if (col < minC) minC = col; if (col > maxC) maxC = col;
                }
                else more = xr.Read();
            }
        }
        if (vals.Count == 0) throw new Exception("分頁「" + sheetName + "」沒有資料。");
        sd.R0 = minR; sd.C0 = minC; sd.NR = maxR - minR + 1; sd.NC = maxC - minC + 1;
        sd.V = new object[sd.NR, sd.NC];
        for (int k = 0; k < vals.Count; k++) sd.V[pos[k][0] - minR, pos[k][1] - minC] = vals[k];
    }
}

class Cand
{
    public int Row, Dist = -1;
    public string Code, Stick, Tool = "";      // Tool = Source /Tool Code (空 = 還沒有機台)
    public string Gas = "", Area = "", Scada = "";
    public Group Grp;
    public bool Single;   // 單獨氣源點 (不在閥箱內)
    public bool NoPos;    // 無法得知是幾柱、數字多少 (例:A2-CO2-L25-2-02-44),不計算差值
    public override string ToString()
    { return Code + (Dist >= 0 ? "    差值 " + Dist : "") + "    VMBStick: " + Stick; }
    public string Label()
    {
        // 和「更新點位」清單同樣寫法:Code-Stick   [機台碼 或 空]
        string key = Stick.Length > 0 ? Code + "-" + Stick : Code;
        string d = Dist >= 0 ? "   差值 " + Dist : "";
        return key + "   [" + (Tool.Length > 0 ? Tool : "空") + "]" + d;
    }
}

// 一組 = 一個閥箱 = 一個 VMB Code (內含 S1~S8,有些到 S10 或更多,少數只有 S1~S4;Stick 依編號數字排序)
class Group
{
    public string Code;
    public int Dist = -1;
    public int Total, Used;                 // 該 VMB Code 在整張表的總點數 / 已使用點數
    public List<Cand> Sticks = new List<Cand>();   // 篩選後仍符合條件的 Stick (依編號排序)
    public bool Single;                      // 單獨氣源點 (一個點就是一組)
    public bool Started { get { return Used > 0; } }

    public static int StickNum(string s)
    {
        Match m = Regex.Match(s, @"(\d+)");
        return m.Success ? int.Parse(m.Groups[1].Value) : int.MaxValue;
    }

    public static int CmpStick(Cand a, Cand b)
    {
        int d = StickNum(a.Stick).CompareTo(StickNum(b.Stick));
        return d != 0 ? d : string.Compare(a.Stick, b.Stick, StringComparison.OrdinalIgnoreCase);
    }

    // 優先順序:差值小的優先 -> 剩餘少的優先 -> (同樣時)已開始使用的優先 -> 代碼
    public static int CmpPriority(Group a, Group b)
    {
        int d = a.Dist.CompareTo(b.Dist);
        if (d != 0) return d;
        d = a.Sticks.Count.CompareTo(b.Sticks.Count);
        if (d != 0) return d;
        if (a.Started != b.Started) return a.Started ? -1 : 1;
        return string.Compare(a.Code, b.Code, StringComparison.OrdinalIgnoreCase);
    }

    public string SticksText()
    {
        List<int> nums = new List<int>();
        bool ok = true;
        foreach (Cand c in Sticks)
        {
            Match m = Regex.Match(c.Stick, @"^[Ss](\d+)$");
            if (!m.Success) { ok = false; break; }
            nums.Add(int.Parse(m.Groups[1].Value));
        }
        if (ok && nums.Count >= 3)
        {
            bool contig = true;
            for (int i = 0; i < nums.Count; i++) if (nums[i] != nums[0] + i) contig = false;
            if (contig) return "S" + nums[0] + "~S" + nums[nums.Count - 1];
        }
        StringBuilder sb = new StringBuilder();
        foreach (Cand c in Sticks) { if (sb.Length > 0) sb.Append(' '); sb.Append(c.Stick); }
        return sb.ToString();
    }

    public string RemainText() { return Single ? "單獨氣源點" : "剩 " + Sticks.Count + " 個 (" + SticksText() + ")"; }
    public string UsedText() { return Single ? "" : Used + "/" + Total; }
    public override string ToString()
    {
        if (Single) return Code + "   差" + Dist + "   單獨氣源點";
        return Code + "   差" + Dist + "   剩" + Sticks.Count + " (" + SticksText() + ")   已用" + Used + "/" + Total;
    }
}

// 資料表中的一個點位 (一列)
class RowItem
{
    public int Row;
    public string Code, Stick, Tool, Mach, Supply, Dept;
    public string Key { get { return Stick.Length > 0 ? Code + "-" + Stick : Code; } }
    public override string ToString()
    {
        string tag = Tool.Length > 0 ? Tool : "空" + (Supply.Length > 0 ? " " + Supply : "");
        return Key + "   [" + tag + "]";
    }
}

// 可打字篩選的下拉選單 (輸入的文字只要出現在項目中就會列出)
class SearchCombo
{
    public ComboBox Cb;
    List<RowItem> all = new List<RowItem>();
    bool busy;
    const int MaxShow = 200;

    public SearchCombo(ComboBox cb)
    {
        Cb = cb;
        cb.DropDownStyle = ComboBoxStyle.DropDown;
        cb.TextUpdate += delegate { OnType(); };
    }

    public void SetItems(List<RowItem> items)
    {
        all = items;
        busy = true;
        Cb.Items.Clear();
        int n = 0;
        foreach (RowItem r in all) { if (n++ >= MaxShow) break; Cb.Items.Add(r); }
        Cb.Text = "";
        busy = false;
    }

    void OnType()
    {
        if (busy) return;
        busy = true;
        string t = Cb.Text;
        int sel = Cb.SelectionStart;
        List<object> hit = new List<object>();
        foreach (RowItem r in all)
        {
            if (t.Length == 0 || r.ToString().IndexOf(t, StringComparison.OrdinalIgnoreCase) >= 0)
            {
                hit.Add(r);
                if (hit.Count >= MaxShow) break;
            }
        }
        Cb.BeginUpdate();
        Cb.Items.Clear();
        Cb.Items.AddRange(hit.ToArray());
        Cb.EndUpdate();
        Cb.Text = t;
        Cb.SelectionStart = sel;
        Cb.SelectionLength = 0;
        Cb.DroppedDown = hit.Count > 0;
        Cursor.Current = Cursors.Default;
        busy = false;
    }

    public RowItem Selected
    {
        get
        {
            RowItem r = Cb.SelectedItem as RowItem;
            if (r != null) return r;
            string t = Cb.Text.Trim();
            if (t.Length == 0) return null;
            foreach (RowItem x in all)
                if (string.Equals(x.Key, t, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(x.ToString(), t, StringComparison.OrdinalIgnoreCase)) return x;
            return null;
        }
    }
}

// 可多選的下拉選單 (按一下展開,每個項目前面有勾選框)
class MultiCombo : Button
{
    List<string> items = new List<string>();
    List<string> chosen = new List<string>();
    string placeholder = "";
    bool busy;
    string snapshot = "";
    CheckedListBox clb;
    ToolStripDropDown dd;
    public event EventHandler Changed;

    protected override void OnPaint(PaintEventArgs e)
    {
        Graphics g = e.Graphics;
        g.Clear(Ui.ParentBg(this));
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
        using (System.Drawing.Drawing2D.GraphicsPath p = Ui.Round(r, 5))
        {
            using (SolidBrush b = new SolidBrush(Enabled ? Color.White : Ui.Inset)) g.FillPath(b, p);
            using (Pen pen = new Pen(Focused ? Ui.Teal : Ui.Line)) g.DrawPath(pen, p);
        }
        TextRenderer.DrawText(g, Text, Font, new Rectangle(Ui.P(8), 0, Width - Ui.P(14), Height), Enabled ? Ui.Txt : Ui.Muted,
            TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding);
    }
    protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
    protected override void OnTextChanged(EventArgs e) { Invalidate(); base.OnTextChanged(e); }
    protected override void OnGotFocus(EventArgs e) { Invalidate(); base.OnGotFocus(e); }
    protected override void OnLostFocus(EventArgs e) { Invalidate(); base.OnLostFocus(e); }

    public MultiCombo()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        FlatStyle = FlatStyle.Flat;
        FlatAppearance.BorderSize = 0;
        Cursor = Cursors.Hand;
        TextAlign = ContentAlignment.MiddleLeft;
        Click += delegate { ShowDrop(); };
        UpdateText();
    }

    public void SetItems(List<string> list)
    {
        items = new List<string>(list);
        items.Sort(StringComparer.CurrentCultureIgnoreCase);
        List<string> keep = new List<string>();
        foreach (string c in chosen) if (items.Contains(c)) keep.Add(c);   // 保留仍然存在的已選項目
        chosen = keep;
        placeholder = "";
        UpdateText();
    }

    public void Reset(string text)
    {
        items = new List<string>();
        chosen = new List<string>();
        placeholder = text;
        Enabled = false;
        UpdateText();
    }

    public void SetAllOnly() { Reset("(全部)"); }

    public List<string> Selected { get { return new List<string>(chosen); } }
    public List<string> Items { get { return new List<string>(items); } }
    // 以程式設定已選項目 (不觸發 Changed)
    public void SetSelected(List<string> sel)
    {
        List<string> keep = new List<string>();
        foreach (string x in sel) if (items.Contains(x) && !keep.Contains(x)) keep.Add(x);
        chosen = keep;
        UpdateText();
    }

    void UpdateText()
    {
        string t;
        if (placeholder.Length > 0) t = placeholder;
        else if (chosen.Count == 0) t = "(全部)  ▾";
        else if (chosen.Count == 1) t = chosen[0] + "  ▾";
        else t = "已選 " + chosen.Count + " 項:" + string.Join("、", chosen.ToArray()) + "  ▾";
        Text = t;
    }

    void ShowDrop()
    {
        if (!Enabled || items.Count == 0) return;
        clb = new CheckedListBox { CheckOnClick = true, BorderStyle = BorderStyle.None, IntegralHeight = false, Font = Font };
        clb.Items.Add("(全部)", chosen.Count == 0);
        foreach (string it in items) clb.Items.Add(it, chosen.Contains(it));
        int rows = Math.Min(items.Count + 1, 12);
        clb.Size = new Size(Math.Max(Width, 240), rows * clb.ItemHeight + 6);
        clb.ItemCheck += OnItemCheck;

        ToolStripControlHost host = new ToolStripControlHost(clb);
        host.Margin = Padding.Empty;
        host.Padding = Padding.Empty;
        host.AutoSize = false;
        host.Size = clb.Size;
        dd = new ToolStripDropDown();
        dd.Padding = Padding.Empty;
        dd.Items.Add(host);
        dd.Closed += OnClosed;
        snapshot = string.Join("\u0001", chosen.ToArray());
        dd.Show(this, new Point(0, Height));
    }

    void OnItemCheck(object sender, ItemCheckEventArgs e)
    {
        if (busy) return;
        if (e.Index == 0)
        {
            if (e.NewValue == CheckState.Checked) chosen.Clear();
            else if (chosen.Count == 0) { e.NewValue = CheckState.Checked; return; }   // 「全部」不能直接取消勾選
        }
        else
        {
            string it = (string)clb.Items[e.Index];
            if (e.NewValue == CheckState.Checked) { if (!chosen.Contains(it)) chosen.Add(it); }
            else chosen.Remove(it);
        }
        UpdateText();
        clb.BeginInvoke(new MethodInvoker(SyncChecks));
    }

    void SyncChecks()
    {
        if (clb == null || clb.IsDisposed) return;
        busy = true;
        clb.SetItemChecked(0, chosen.Count == 0);
        for (int i = 1; i < clb.Items.Count; i++) clb.SetItemChecked(i, chosen.Contains((string)clb.Items[i]));
        busy = false;
    }

    void OnClosed(object sender, ToolStripDropDownClosedEventArgs e)
    {
        string now = string.Join("\u0001", chosen.ToArray());
        if (now != snapshot && Changed != null) Changed(this, EventArgs.Empty);
    }
}

// 可打字慢慢篩選的下拉選單 (輸入的文字只要出現在項目中就會列出)
class FilterCombo
{
    public ComboBox Cb;
    List<string> all = new List<string>();
    bool busy;
    string prefix = "";      // 已輸入的前幾個氣體 (含最後一個分隔符號)
    public const string AllText = "(全部)";
    const int MaxShow = 1000;
    static readonly char[] Seps = { ',', '，', '、', ';', '；', '\r', '\n' };

    public FilterCombo(ComboBox cb)
    {
        Cb = cb;
        cb.DropDownStyle = ComboBoxStyle.DropDown;
        cb.TextUpdate += delegate { OnType(); };
        cb.Leave += delegate { Normalize(); };
        cb.SelectionChangeCommitted += delegate
        {
            if (busy || prefix.Length == 0) return;
            string pre = prefix;
            cb.BeginInvoke((MethodInvoker)delegate
            {
                string item = Cb.Text;
                if (item == AllText) return;
                busy = true; Cb.Text = pre + item; Cb.SelectionStart = Cb.Text.Length; prefix = ""; busy = false;
            });
        };
    }

    bool HasExact(string t)
    {
        foreach (string x in all) if (string.Equals(x, t, StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    string Exact(string t)
    {
        foreach (string x in all) if (string.Equals(x, t, StringComparison.OrdinalIgnoreCase)) return x;
        return null;
    }

    // 輸入的文字拆成多個氣體:整串剛好是一個氣體名稱 (例 HP H2) 就不拆;否則以逗號、頓號、分號或空白分開
    List<string> Tokens(string text)
    {
        List<string> r = new List<string>();
        string t = text.Trim();
        if (t.Length == 0) return r;
        if (HasExact(t)) { r.Add(t); return r; }
        foreach (string part in t.Split(Seps))
        {
            string q = part.Trim();
            if (q.Length == 0) continue;
            if (HasExact(q)) { r.Add(q); continue; }
            foreach (string w in q.Split(new char[] { ' ', '\t', '\u3000' }))
                if (w.Length > 0) r.Add(w);
        }
        return r;
    }

    public void SetItems(List<string> items)
    {
        string prev = Cb.Text.Trim();
        all = new List<string>(items);
        all.Sort(StringComparer.CurrentCultureIgnoreCase);
        busy = true;
        prefix = "";
        Fill("", true);
        bool keep = false;
        if (prev.Length > 0 && prev != AllText)
        {
            keep = true;
            foreach (string t in Tokens(prev)) if (!HasExact(t)) keep = false;
        }
        Cb.Text = keep ? prev : AllText;
        busy = false;
    }

    void Fill(string filter, bool withAll)
    {
        Cb.BeginUpdate();
        Cb.Items.Clear();
        if (filter.Length == 0 && withAll) Cb.Items.Add(AllText);
        int n = 0;
        foreach (string x in all)
        {
            if (filter.Length > 0 && x.IndexOf(filter, StringComparison.OrdinalIgnoreCase) < 0) continue;
            Cb.Items.Add(x);
            if (++n >= MaxShow) break;
        }
        Cb.EndUpdate();
    }

    void OnType()
    {
        if (busy) return;
        busy = true;
        string t = Cb.Text;
        int sel = Cb.SelectionStart;
        // 以最後一個分隔符號 (逗號、頓號、分號、空白) 之後的文字當作目前要找的氣體
        // 若整串剛好是一個氣體名稱 (例 HP H2) 就整串比對
        string filter, pre = "";
        if (HasExact(t.Trim()) || (t.IndexOfAny(Seps) < 0 && t.IndexOf(' ') < 0))
            filter = t.Trim();
        else
        {
            int k = Math.Max(t.LastIndexOfAny(Seps), Math.Max(t.LastIndexOf(' '), t.LastIndexOf('\u3000')));
            pre = t.Substring(0, k + 1);
            filter = t.Substring(k + 1).Trim();
        }
        prefix = pre;
        Fill(filter, pre.Length == 0);
        Cb.Text = t;
        Cb.SelectionStart = sel;
        Cb.SelectionLength = 0;
        Cb.DroppedDown = Cb.Items.Count > 0;
        Cursor.Current = Cursors.Default;
        busy = false;
    }

    // 離開欄位時:空白 -> 全部;不完整的名稱只剩唯一符合的項目 -> 自動帶入
    void Normalize()
    {
        if (busy || !Cb.Enabled) return;
        busy = true;
        string t = Cb.Text.Trim();
        if (t.Length == 0) Cb.Text = AllText;
        else if (t != AllText)
        {
            List<string> toks = Tokens(t);
            List<string> outv = new List<string>();
            foreach (string tk in toks)
            {
                if (HasExact(tk)) { outv.Add(Exact(tk)); continue; }
                string only = null; int n = 0;
                foreach (string x in all)
                    if (x.IndexOf(tk, StringComparison.OrdinalIgnoreCase) >= 0) { only = x; n++; }
                outv.Add(n == 1 ? only : tk);
            }
            if (outv.Count > 0) Cb.Text = string.Join(", ", outv.ToArray());
        }
        prefix = "";
        busy = false;
    }

    public bool Invalid
    {
        get
        {
            if (!Cb.Enabled) return false;
            string t = Cb.Text.Trim();
            if (t.Length == 0 || t == AllText) return false;
            foreach (string tk in Tokens(t)) if (!HasExact(tk)) return true;
            return false;
        }
    }

    // 不在清單中的輸入 (給提示訊息用)
    public string FirstInvalid()
    {
        foreach (string tk in Tokens(Cb.Text.Trim())) if (!HasExact(tk)) return tk;
        return Cb.Text.Trim();
    }

    // 清單裡第一個符合條件的氣體 (找不到回傳 null)
    public string FirstWhere(Predicate<string> match)
    {
        foreach (string x in all) if (match(x)) return x;
        return null;
    }

    // null = 全部 (不篩選);多個氣體以 \u0001 相連
    public string Value
    {
        get
        {
            if (!Cb.Enabled) return null;
            string t = Cb.Text.Trim();
            if (t.Length == 0 || t == AllText) return null;
            List<string> v = new List<string>();
            foreach (string tk in Tokens(t)) { string e = Exact(tk); if (e != null && !InListCI(v, e)) v.Add(e); }
            return v.Count == 0 ? null : string.Join("\u0001", v.ToArray());
        }
    }

    static bool InListCI(List<string> l, string x)
    {
        foreach (string y in l) if (string.Equals(y, x, StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    public void Reset(string text)
    {
        busy = true;
        all = new List<string>();
        Cb.Items.Clear();
        Cb.Text = text;
        Cb.Enabled = false;
        prefix = "";
        busy = false;
    }

    public void SetAllOnly() { Reset(AllText); }
}

// ===== 單線圖 PDF 讀取 (不需安裝任何東西:自行解析 AutoCAD 輸出的 PDF 文字) =====
class PdfRun { public double X, Y, Size; public string Text = ""; }

class PdfGroup
{
    public string Gas = "", PipeSize = "", Code = "", Pressure = "", Flow = "", ChamberId = "", Chamber = "", Floor = "", PFAlt = "";
    public List<string> ChamberList = new List<string>();      // 合併前每個腔體各自的名稱 (開Tee時每格各填一個)
    public string PF { get { return Pressure.Length > 0 ? Pressure + "/" + Flow : ""; } }
}

class PdfDrawing
{
    public string Tool = "", Odd = "", AreaCode = "", Floor = "", FileName = "", Dept = "", Eq = "", Pos = "", Micap = "", Bay = "";
    public List<PdfGroup> Groups = new List<PdfGroup>();
    public List<PdfRun> Runs = new List<PdfRun>();
    public static PdfDrawing Last;

    // ---------- PDF 結構 ----------
    class PdfFile
    {
        public byte[] Data; public string L;
        public Dictionary<int, string> Body = new Dictionary<int, string>();
        public Dictionary<int, int> BodyStart = new Dictionary<int, int>();

        public PdfFile(byte[] data)
        {
            Data = data;
            L = Encoding.GetEncoding(28591).GetString(data);
            foreach (Match m in Regex.Matches(L, @"(?<!\d)(\d+)\s+\d+\s+obj\b"))
            {
                int num = int.Parse(m.Groups[1].Value);
                int st = m.Index + m.Length;
                int sp = L.IndexOf("stream", st, StringComparison.Ordinal);
                int eo = L.IndexOf("endobj", st, StringComparison.Ordinal);
                if (eo < 0) continue;
                if (sp >= 0 && sp < eo)
                {
                    int es = L.IndexOf("endstream", sp, StringComparison.Ordinal);
                    eo = L.IndexOf("endobj", es >= 0 ? es : sp, StringComparison.Ordinal);
                    if (eo < 0) continue;
                }
                Body[num] = L.Substring(st, eo - st);
                BodyStart[num] = st;
            }
            // 壓縮物件串流 (ObjStm):把裡面的物件展開
            List<int> osn = new List<int>();
            foreach (int k in Body.Keys) { string dd = Dict(k); if (dd.IndexOf("/ObjStm", StringComparison.Ordinal) >= 0) osn.Add(k); }
            foreach (int k in osn)
            {
                try
                {
                    string d = Dict(k);
                    Match nm = Regex.Match(d, @"/N\s+(\d+)"), fm = Regex.Match(d, @"/First\s+(\d+)");
                    if (!nm.Success || !fm.Success) continue;
                    int n = int.Parse(nm.Groups[1].Value), first = int.Parse(fm.Groups[1].Value);
                    string t = Encoding.GetEncoding(28591).GetString(Stream(k));
                    MatchCollection hm = Regex.Matches(t.Substring(0, Math.Min(first, t.Length)), @"(\d+)\s+(\d+)");
                    for (int i = 0; i < hm.Count && i < n; i++)
                    {
                        int num = int.Parse(hm[i].Groups[1].Value), off = int.Parse(hm[i].Groups[2].Value);
                        int end = (i + 1 < hm.Count) ? first + int.Parse(hm[i + 1].Groups[2].Value) : t.Length;
                        int begin = first + off;
                        if (begin >= t.Length || end > t.Length || end < begin) continue;
                        if (!Body.ContainsKey(num)) { Body[num] = t.Substring(begin, end - begin); BodyStart[num] = -1; }
                    }
                }
                catch { }
            }
        }

        public string Dict(int n)
        {
            string b; if (!Body.TryGetValue(n, out b)) return "";
            int sp = b.IndexOf("stream", StringComparison.Ordinal);
            return sp >= 0 ? b.Substring(0, sp) : b;
        }

        public byte[] Stream(int n)
        {
            string b; if (!Body.TryGetValue(n, out b)) return new byte[0];
            int sp = b.IndexOf("stream", StringComparison.Ordinal);
            if (sp < 0) return new byte[0];
            int s = sp + 6;
            if (s < b.Length && b[s] == '\r') s++;
            if (s < b.Length && b[s] == '\n') s++;
            int es = b.LastIndexOf("endstream", StringComparison.Ordinal);
            if (es < s) es = b.Length;
            int len = es - s;
            while (len > 0 && (b[s + len - 1] == '\r' || b[s + len - 1] == '\n')) len--;
            int abs = BodyStart[n] + s;
            byte[] raw = new byte[len];
            Array.Copy(Data, abs, raw, 0, len);
            string d = b.Substring(0, sp);
            if (d.IndexOf("FlateDecode", StringComparison.Ordinal) >= 0) return Inflate(raw);
            if (Regex.IsMatch(d, @"/Filter\s*(\[\s*)?/\w+") && d.IndexOf("/Filter", StringComparison.Ordinal) >= 0)
                throw new Exception("這份 PDF 的內容壓縮方式目前無法讀取。");
            return raw;
        }

        static byte[] Inflate(byte[] raw)
        {
            using (System.IO.MemoryStream ms = new System.IO.MemoryStream(raw, 2, raw.Length - 2))
            using (System.IO.Compression.DeflateStream ds = new System.IO.Compression.DeflateStream(ms, System.IO.Compression.CompressionMode.Decompress))
            using (System.IO.MemoryStream outp = new System.IO.MemoryStream())
            {
                byte[] buf = new byte[8192]; int r;
                while ((r = ds.Read(buf, 0, buf.Length)) > 0) outp.Write(buf, 0, r);
                return outp.ToArray();
            }
        }
    }

    class FontMap { public Dictionary<int, string> Map = new Dictionary<int, string>(); public int Len = 2; }

    static string HexToUtf16(string hex)
    {
        if (hex.Length % 4 != 0) hex = hex.PadLeft(hex.Length + (4 - hex.Length % 4), '0');
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < hex.Length; i += 4) sb.Append((char)Convert.ToInt32(hex.Substring(i, 4), 16));
        return sb.ToString();
    }

    static FontMap ParseCMap(string t)
    {
        FontMap fm = new FontMap();
        Match cs = Regex.Match(t, @"begincodespacerange\s*<([0-9A-Fa-f]+)>");
        if (cs.Success) fm.Len = Math.Max(1, cs.Groups[1].Value.Length / 2);
        foreach (Match blk in Regex.Matches(t, @"beginbfchar(.*?)endbfchar", RegexOptions.Singleline))
            foreach (Match m in Regex.Matches(blk.Groups[1].Value, @"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>"))
                fm.Map[Convert.ToInt32(m.Groups[1].Value, 16)] = HexToUtf16(m.Groups[2].Value);
        foreach (Match blk in Regex.Matches(t, @"beginbfrange(.*?)endbfrange", RegexOptions.Singleline))
            foreach (Match m in Regex.Matches(blk.Groups[1].Value, @"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(\[[^\]]*\]|<[0-9A-Fa-f]+>)"))
            {
                int lo = Convert.ToInt32(m.Groups[1].Value, 16), hi = Convert.ToInt32(m.Groups[2].Value, 16);
                string dst = m.Groups[3].Value;
                if (dst[0] == '[')
                {
                    int k = lo;
                    foreach (Match d in Regex.Matches(dst, @"<([0-9A-Fa-f]+)>")) { if (k > hi) break; fm.Map[k++] = HexToUtf16(d.Groups[1].Value); }
                }
                else
                {
                    string b = HexToUtf16(dst.Substring(1, dst.Length - 2));
                    for (int c = lo; c <= hi && c - lo < 70000; c++)
                    {
                        if (b.Length == 0) break;
                        char[] ch = b.ToCharArray();
                        ch[ch.Length - 1] = (char)(ch[ch.Length - 1] + (c - lo));
                        fm.Map[c] = new string(ch);
                    }
                }
            }
        return fm;
    }

    // ---------- 內容串流:取出每一段文字與位置 ----------
    class PStr { public byte[] B; }

    static List<object> Tokens(string c)
    {
        List<object> res = new List<object>();
        int i = 0, n = c.Length;
        List<List<object>> arr = new List<List<object>>();
        while (i < n)
        {
            char ch = c[i];
            if (char.IsWhiteSpace(ch) || ch == '\0') { i++; continue; }
            object tok = null;
            if (ch == '%') { while (i < n && c[i] != '\n' && c[i] != '\r') i++; continue; }
            else if (ch == '[') { arr.Add(new List<object>()); i++; continue; }
            else if (ch == ']')
            {
                i++;
                if (arr.Count > 0) { tok = arr[arr.Count - 1]; arr.RemoveAt(arr.Count - 1); } else continue;
            }
            else if (ch == '<' && i + 1 < n && c[i + 1] == '<') { i += 2; continue; }
            else if (ch == '>' && i + 1 < n && c[i + 1] == '>') { i += 2; continue; }
            else if (ch == '<')
            {
                int e = c.IndexOf('>', i);
                if (e < 0) break;
                string hex = Regex.Replace(c.Substring(i + 1, e - i - 1), @"\s+", "");
                if (hex.Length % 2 == 1) hex += "0";
                byte[] b = new byte[hex.Length / 2];
                for (int k = 0; k < b.Length; k++) b[k] = Convert.ToByte(hex.Substring(k * 2, 2), 16);
                tok = new PStr { B = b };
                i = e + 1;
            }
            else if (ch == '(')
            {
                List<byte> b = new List<byte>(); int depth = 1; i++;
                while (i < n && depth > 0)
                {
                    char x = c[i];
                    if (x == '\\' && i + 1 < n)
                    {
                        char y = c[i + 1]; i += 2;
                        if (y == 'n') b.Add(10); else if (y == 'r') b.Add(13); else if (y == 't') b.Add(9);
                        else if (y == 'b') b.Add(8); else if (y == 'f') b.Add(12);
                        else if (y >= '0' && y <= '7')
                        {
                            int v = y - '0', cnt = 1;
                            while (cnt < 3 && i < n && c[i] >= '0' && c[i] <= '7') { v = v * 8 + (c[i] - '0'); i++; cnt++; }
                            b.Add((byte)v);
                        }
                        else if (y == '\r' || y == '\n') { }
                        else b.Add((byte)y);
                        continue;
                    }
                    if (x == '(') depth++;
                    else if (x == ')') { depth--; if (depth == 0) { i++; break; } }
                    b.Add((byte)x); i++;
                }
                tok = new PStr { B = b.ToArray() };
            }
            else
            {
                int s = i;
                if (ch == '/') i++;
                while (i < n && !char.IsWhiteSpace(c[i]) && "[]<>()/%".IndexOf(c[i]) < 0) i++;
                string w = c.Substring(s, i - s);
                double d;
                if (ch != '/' && double.TryParse(w, NumberStyles.Float, CultureInfo.InvariantCulture, out d)) tok = d;
                else tok = w;
            }
            if (tok == null) continue;
            if (arr.Count > 0) arr[arr.Count - 1].Add(tok); else res.Add(tok);
        }
        return res;
    }

    // 有些 PDF 字型的對照表把英數字整體位移了 0x101 (例如 "1/4" 變成 "Ĳİ4ģ"),在這裡還原
    static string FixShift(string t)
    {
        bool any = false;
        foreach (char ch in t) if (ch >= '\u0121' && ch <= '\u017f') { any = true; break; }
        if (!any) return t;
        StringBuilder sb = new StringBuilder();
        foreach (char ch in t) sb.Append(ch >= '\u0121' && ch <= '\u017f' ? (char)(ch - 0x101) : ch);
        return sb.ToString();
    }

    static string Decode(object o, FontMap fm)
    {
        PStr s = o as PStr; if (s == null) return "";
        StringBuilder sb = new StringBuilder();
        int len = fm != null ? fm.Len : 1;
        for (int i = 0; i + len <= s.B.Length; i += len)
        {
            int code = 0;
            for (int k = 0; k < len; k++) code = code * 256 + s.B[i + k];
            string t;
            if (fm != null && fm.Map.TryGetValue(code, out t)) sb.Append(t);
            else if (len == 1 && code >= 32) sb.Append((char)code);
            else if (len == 2 && code >= 0x121 && code <= 0x17f) sb.Append((char)(code - 0x101));   // 細明體/新細明體:對照表漏列時,字形編號 = ASCII + 0x101
        }
        return sb.ToString();
    }

    static PdfRun MakeRun(double e, double f, double size, double a, double b, double c, double d, double A, double B, double C, double D, double E, double F, string txt)
    {
        PdfRun r = new PdfRun();
        r.X = e * A + f * C + E; r.Y = e * B + f * D + F;
        r.Size = size * Math.Sqrt(Math.Abs(a * d - b * c)) * Math.Sqrt(Math.Abs(A * D - B * C));
        r.Text = txt;
        return r;
    }

    static void ParseText(string content, Dictionary<string, FontMap> fonts, List<PdfRun> runs)
    {
        List<object> toks = Tokens(content);
        List<object> st = new List<object>();
        double a = 1, b = 0, c = 0, d = 1, e = 0, f = 0, size = 10;
        double A = 1, B = 0, C = 0, D = 1, E = 0, F = 0;          // 目前的座標轉換 (cm)
        List<double[]> gs = new List<double[]>();
        FontMap cur = null;
        foreach (object t in toks)
        {
            string op = t as string;
            if (op == null || (op.Length > 0 && op[0] == '/')) { st.Add(t); continue; }
            switch (op)
            {
                case "q": gs.Add(new double[] { A, B, C, D, E, F }); break;
                case "Q":
                    if (gs.Count > 0) { double[] g0 = gs[gs.Count - 1]; gs.RemoveAt(gs.Count - 1); A = g0[0]; B = g0[1]; C = g0[2]; D = g0[3]; E = g0[4]; F = g0[5]; }
                    break;
                case "cm":
                    if (st.Count >= 6 && st[st.Count - 6] is double)
                    {
                        double m0 = (double)st[st.Count - 6], m1 = (double)st[st.Count - 5], m2 = (double)st[st.Count - 4];
                        double m3 = (double)st[st.Count - 3], m4 = (double)st[st.Count - 2], m5 = (double)st[st.Count - 1];
                        double nA = m0 * A + m1 * C, nB = m0 * B + m1 * D, nC = m2 * A + m3 * C, nD = m2 * B + m3 * D;
                        double nE = m4 * A + m5 * C + E, nF = m4 * B + m5 * D + F;
                        A = nA; B = nB; C = nC; D = nD; E = nE; F = nF;
                    }
                    break;
                case "BT": a = 1; b = 0; c = 0; d = 1; e = 0; f = 0; break;
                case "Tf":
                    if (st.Count >= 2)
                    {
                        string fn = st[st.Count - 2] as string; if (fn != null && fn.StartsWith("/")) fn = fn.Substring(1);
                        FontMap fm; cur = (fn != null && fonts.TryGetValue(fn, out fm)) ? fm : null;
                        if (st[st.Count - 1] is double) size = (double)st[st.Count - 1];
                    }
                    break;
                case "Tm":
                    if (st.Count >= 6 && st[st.Count - 6] is double)
                    {
                        a = (double)st[st.Count - 6]; b = (double)st[st.Count - 5]; c = (double)st[st.Count - 4];
                        d = (double)st[st.Count - 3]; e = (double)st[st.Count - 2]; f = (double)st[st.Count - 1];
                    }
                    break;
                case "Td":
                case "TD":
                    if (st.Count >= 2 && st[st.Count - 1] is double && st[st.Count - 2] is double)
                    {
                        double tx = (double)st[st.Count - 2], ty = (double)st[st.Count - 1];
                        e += a * tx + c * ty; f += b * tx + d * ty;
                    }
                    break;
                case "Tj":
                case "'":
                case "\"":
                    if (st.Count >= 1)
                    {
                        string txt = Decode(st[st.Count - 1], cur);
                        if (txt.Trim().Length > 0) runs.Add(MakeRun(e, f, size, a, b, c, d, A, B, C, D, E, F, txt));
                    }
                    break;
                case "TJ":
                    if (st.Count >= 1)
                    {
                        List<object> arr = st[st.Count - 1] as List<object>;
                        if (arr != null)
                        {
                            StringBuilder sb = new StringBuilder();
                            foreach (object o in arr)
                            {
                                if (o is PStr) sb.Append(Decode(o, cur));
                                else if (o is double && (double)o < -250 && sb.Length > 0 && sb[sb.Length - 1] != ' ') sb.Append(' ');
                            }
                            if (sb.ToString().Trim().Length > 0) runs.Add(MakeRun(e, f, size, a, b, c, d, A, B, C, D, E, F, sb.ToString()));
                        }
                    }
                    break;
            }
            st.Clear();
        }
    }

    // ---------- 讀檔 ----------
    static string Inherit(PdfFile pf, string dict, string key)
    {
        // 取得頁面的某個屬性 (沒有就往 /Parent 找)
        string cur = dict;
        for (int guard = 0; guard < 10 && cur.Length > 0; guard++)
        {
            int i = cur.IndexOf(key, StringComparison.Ordinal);
            if (i >= 0) return cur;
            Match pm = Regex.Match(cur, @"/Parent\s+(\d+)\s+\d+\s+R");
            if (!pm.Success) break;
            cur = pf.Dict(int.Parse(pm.Groups[1].Value));
        }
        return "";
    }

    static void CollectPages(PdfFile pf, int node, List<int> pages, int depth)
    {
        if (depth > 12) return;
        string d = pf.Dict(node);
        if (Regex.IsMatch(d, @"/Type\s*/Pages(?![A-Za-z])") || (d.IndexOf("/Kids", StringComparison.Ordinal) >= 0 && !Regex.IsMatch(d, @"/Type\s*/Page(?![A-Za-z])")))
        {
            Match km = Regex.Match(d, @"/Kids\s*\[([^\]]*)\]");
            if (km.Success)
                foreach (Match m in Regex.Matches(km.Groups[1].Value, @"(\d+)\s+\d+\s+R")) CollectPages(pf, int.Parse(m.Groups[1].Value), pages, depth + 1);
        }
        else if (Regex.IsMatch(d, @"/Type\s*/Page(?![A-Za-z])")) pages.Add(node);
    }

    static Dictionary<string, FontMap> PageFonts(PdfFile pf, string page)
    {
        Dictionary<string, FontMap> fonts = new Dictionary<string, FontMap>();
        string res = Inherit(pf, page, "/Resources");
        int ri = res.IndexOf("/Resources", StringComparison.Ordinal);
        if (ri < 0) return fonts;
        string after = res.Substring(ri + 10);
        Match rm = Regex.Match(after, @"^\s*(\d+)\s+\d+\s+R");
        string rdict = rm.Success ? pf.Dict(int.Parse(rm.Groups[1].Value)) : after;
        string fontDict = "";
        Match fm0 = Regex.Match(rdict, @"/Font\s*(\d+)\s+\d+\s+R");
        if (fm0.Success) fontDict = pf.Dict(int.Parse(fm0.Groups[1].Value));
        else
        {
            int fi = rdict.IndexOf("/Font", StringComparison.Ordinal);
            if (fi >= 0)
            {
                int s0 = rdict.IndexOf("<<", fi, StringComparison.Ordinal), depth = 0, j = s0;
                for (; j >= 0 && j < rdict.Length - 1; j++)
                {
                    if (rdict[j] == '<' && rdict[j + 1] == '<') { depth++; j++; }
                    else if (rdict[j] == '>' && rdict[j + 1] == '>') { depth--; j++; if (depth == 0) break; }
                }
                if (s0 >= 0) fontDict = rdict.Substring(s0, Math.Min(j, rdict.Length - 1) - s0 + 2);
            }
        }
        foreach (Match m in Regex.Matches(fontDict, @"/([^\s/<>\[\]()]+)\s+(\d+)\s+\d+\s+R"))
        {
            string fd = pf.Dict(int.Parse(m.Groups[2].Value));
            Match tu = Regex.Match(fd, @"/ToUnicode\s+(\d+)\s+\d+\s+R");
            FontMap fmap = null;
            if (tu.Success) { try { fmap = ParseCMap(Encoding.GetEncoding(28591).GetString(pf.Stream(int.Parse(tu.Groups[1].Value)))); } catch { fmap = null; } }
            fonts[m.Groups[1].Value] = fmap;
        }
        return fonts;
    }

    public static PdfDrawing Load(string path)
    {
        PdfFile pf = new PdfFile(System.IO.File.ReadAllBytes(path));
        if (pf.L.IndexOf("/Encrypt", StringComparison.Ordinal) >= 0) throw new Exception("這份 PDF 有加密,無法讀取。");

        // 頁面順序:由根節點 /Kids 走;走不到就用物件編號
        List<int> pages = new List<int>();
        foreach (int k in new List<int>(pf.Body.Keys))
        {
            string dct = pf.Dict(k);
            if (Regex.IsMatch(dct, @"/Type\s*/Pages(?![A-Za-z])") && dct.IndexOf("/Parent", StringComparison.Ordinal) < 0) { CollectPages(pf, k, pages, 0); break; }
        }
        if (pages.Count == 0)
        {
            List<int> ks = new List<int>(pf.Body.Keys); ks.Sort();
            foreach (int k in ks) if (Regex.IsMatch(pf.Dict(k), @"/Type\s*/Page(?![A-Za-z])")) pages.Add(k);
        }
        if (pages.Count == 0) throw new Exception("PDF 裡找不到頁面內容。");

        PdfDrawing dwg = new PdfDrawing();
        dwg.FileName = System.IO.Path.GetFileName(path);
        int pi = 0;
        foreach (int pn in pages)
        {
            string page = pf.Dict(pn);
            Dictionary<string, FontMap> fonts = PageFonts(pf, page);
            Match cm = Regex.Match(page, @"/Contents\s*(\[[^\]]*\]|\d+\s+\d+\s+R)");
            if (!cm.Success) { pi++; continue; }
            List<int> cids = new List<int>();
            foreach (Match m in Regex.Matches(cm.Groups[1].Value, @"(\d+)\s+\d+\s+R"))
            {
                int cn = int.Parse(m.Groups[1].Value);
                string cd = pf.Dict(cn);
                if (cd.IndexOf("stream", StringComparison.Ordinal) < 0 && pf.Body.ContainsKey(cn) && pf.Body[cn].Trim().StartsWith("["))
                    foreach (Match m2 in Regex.Matches(pf.Body[cn], @"(\d+)\s+\d+\s+R")) cids.Add(int.Parse(m2.Groups[1].Value));
                else cids.Add(cn);
            }
            List<PdfRun> pr = new List<PdfRun>();
            foreach (int cn in cids)
            {
                string content = Encoding.GetEncoding(28591).GetString(pf.Stream(cn));
                ParseText(content, fonts, pr);
            }
            // 多頁時把後面的頁往下接,讓版面由上到下連續
            foreach (PdfRun r in pr) { r.Y -= pi * 100000.0; dwg.Runs.Add(r); }
            pi++;
        }
        if (dwg.Runs.Count == 0) throw new Exception("PDF 裡讀不到文字 (可能是掃描檔或文字已轉成線條)。");
        Last = dwg;
        dwg.Analyze();
        return dwg;
    }

    // ---------- 分析:圖框資訊與 Special Gas 氣體組 ----------
    static string NormDate(string s)
    {
        Match m = Regex.Match(s, @"(\d{4})/(\d{1,2})/(\d{1,2})");
        if (!m.Success) return "";
        return m.Groups[1].Value + "/" + int.Parse(m.Groups[2].Value).ToString("00") + "/" + int.Parse(m.Groups[3].Value).ToString("00");
    }

    void Analyze()
    {
        // 圖框資訊
        foreach (PdfRun r in Runs)
        {
            string t = r.Text.Trim();
            if (Odd.Length == 0 && t.IndexOf("ODD", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                string nd = NormDate(t);
                if (nd.Length == 0)
                    foreach (PdfRun q in Runs)
                        if (q != r && Math.Abs(q.Y - r.Y) <= r.Size * 0.7 && q.X > r.X) { nd = NormDate(q.Text); if (nd.Length > 0) break; }
                Odd = nd;
            }
            if (Tool.Length == 0 && Regex.IsMatch(t, @"TOOL\s*ID", RegexOptions.IgnoreCase) && !Regex.IsMatch(t, "MICAP", RegexOptions.IgnoreCase))
            {
                PdfRun best = null;
                foreach (PdfRun q in Runs)
                    if (q != r && Math.Abs(q.Y - r.Y) <= r.Size * 0.7 && q.X > r.X && Regex.IsMatch(q.Text.Trim(), @"^[A-Za-z0-9][A-Za-z0-9_\-]{4,}$"))
                        if (best == null || q.X < best.X) best = q;
                if (best != null) Tool = best.Text.Trim();
            }
        }
        // MICAP ID (= Micap No.):標籤右邊同一列的數字
        foreach (PdfRun r in Runs)
        {
            if (Micap.Length > 0) break;
            if (!Regex.IsMatch(r.Text.Trim(), @"^MICAP\s*(ID|NO\.?)?\s*[:\uff1a]?$", RegexOptions.IgnoreCase)) continue;
            PdfRun best = null;
            foreach (PdfRun q in Runs)
                if (q != r && Math.Abs(q.Y - r.Y) <= r.Size * 0.7 && q.X > r.X && Regex.IsMatch(q.Text.Trim(), @"^\d{5,}$"))
                    if (best == null || q.X < best.X) best = q;
            if (best != null) Micap = best.Text.Trim();
        }
        // Bay 位:「Bay」標籤右邊同一列的代號 (例如 209W、P11E、D09)
        foreach (PdfRun r in Runs)
        {
            if (Bay.Length > 0) break;
            if (!string.Equals(r.Text.Trim(), "Bay", StringComparison.OrdinalIgnoreCase)) continue;
            PdfRun best = null;
            foreach (PdfRun q in Runs)
                if (q != r && Math.Abs(q.Y - r.Y) <= r.Size * 0.9 && q.X > r.X && Regex.IsMatch(q.Text.Trim(), @"^[A-Za-z0-9]{2,6}$"))
                    if (best == null || q.X < best.X) best = q;
            if (best != null) Bay = best.Text.Trim().ToUpper();
        }
        // AREA/DEPT、PHASE/EQ(K)、柱位
        Dept = RightOf("AREA/DEPT"); Eq = RightOf("PHASE/EQ(K)");
        foreach (PdfRun r in Runs)
            if (r.Text.Trim() == "Bay")
            {
                foreach (PdfRun q in Runs)
                {
                    if (q == r || Math.Abs(q.Y - r.Y) > 0.7 * r.Size || q.X >= r.X) continue;
                    Match pm = Regex.Match(q.Text.Trim(), @"^(\d+(?:\.\d+)?\s*/\s*[A-Za-z])(?![A-Za-z0-9])");
                    if (pm.Success) { Pos = Regex.Replace(pm.Groups[1].Value, @"\s+", ""); break; }
                }
                if (Pos.Length > 0) break;
            }

        // 區域 / 樓層:優先找「A1/L30」「A2-1/L30」這種,找不到就用標題欄「區域:P1區」
        double lowY = double.MaxValue;
        foreach (PdfRun r in Runs)
        {
            Match m = Regex.Match(r.Text.Trim(), @"^([A-Za-z]\d+(?:-\d+[A-Za-z]?)?)\s*/\s*(L\d+)$", RegexOptions.IgnoreCase);
            if (m.Success && r.Y < lowY) { lowY = r.Y; AreaCode = m.Groups[1].Value.ToUpper(); Floor = m.Groups[2].Value.ToUpper(); }
        }
        if (AreaCode.Length == 0)
        {
            foreach (PdfRun r in Runs)
            {
                string t = r.Text.Trim();
                if (t.IndexOf("\u5340\u57df", StringComparison.Ordinal) < 0) continue;      // 區域
                Match m = Regex.Match(t, "\u5340\u57df\\s*[:\uff1a]?\\s*([A-Za-z][A-Za-z0-9\\-]*)");
                if (m.Success) { AreaCode = m.Groups[1].Value.ToUpper(); break; }
                PdfRun best = null;
                foreach (PdfRun q in Runs)
                    if (q != r && Math.Abs(q.Y - r.Y) <= r.Size * 0.7 && q.X > r.X && Regex.IsMatch(q.Text.Trim(), "^[A-Za-z][A-Za-z0-9\\-]*(\u5340)?$"))
                        if (best == null || q.X < best.X) best = q;
                if (best != null) { AreaCode = best.Text.Trim().TrimEnd(new char[] { '\u5340' }).ToUpper(); break; }
            }
        }
        if (Floor.Length == 0)
        {
            lowY = double.MaxValue;
            foreach (PdfRun r in Runs)
            {
                Match m = Regex.Match(r.Text.Trim(), @"^[A-Za-z0-9\-]+\s*/\s*(L\d+)$", RegexOptions.IgnoreCase);
                if (m.Success && r.Y < lowY) { lowY = r.Y; Floor = m.Groups[1].Value.ToUpper(); }
            }
        }

        // Special Gas 區域:標題以下,到下一個同樣大小的標題之前 (沒有標題就整份都算)
        PdfRun head = null;
        foreach (PdfRun r in Runs) if (Regex.IsMatch(r.Text.Trim(), @"^Special\s+Gas$", RegexOptions.IgnoreCase)) { head = r; break; }
        double topY = head != null ? head.Y : double.MaxValue;
        double endY = double.MinValue;
        if (head != null)
            foreach (PdfRun r in Runs)
                if (r.Y < head.Y - 1 && r.Size >= head.Size * 0.95 && r.Y > endY && !Regex.IsMatch(r.Text.Trim(), @"^Special\s+Gas$", RegexOptions.IgnoreCase)
                    && r.Text.Trim().Length <= 40 && Regex.IsMatch(r.Text.Trim(), @"^[A-Za-z ]+$")) endY = r.Y;

        // 每個氣體組都從「氣體名稱 管徑」那一行開始 (例:HF 1/4")
        Regex gasRe = new Regex("^([^\"]*?[A-Za-z][^\"]*?)\\s+(\\d+(?:/\\d+)?(?:\"|\u201d|\u2033|nch|inch))$");
        List<PdfRun> anchors = new List<PdfRun>();
        List<string[]> anchorInfo = new List<string[]>();
        foreach (PdfRun r in Runs)
        {
            if (r.Y >= topY || r.Y <= endY) continue;
            Match gm = gasRe.Match(r.Text.Trim());
            string gname, gsize;
            if (gm.Success) { gname = gm.Groups[1].Value.Trim(); gsize = gm.Groups[2].Value; }
            else
            {
                // 氣體名稱與管徑分成兩段文字 (同一列,管徑在右邊)
                string t0 = r.Text.Trim();
                if (t0.Length == 0 || t0.Length > 40 || t0.IndexOf('"') >= 0 || !Regex.IsMatch(t0, "[A-Za-z]") || Regex.IsMatch(t0, @"^\d+(/\d+)?$")) continue;
                PdfRun sz = null;
                foreach (PdfRun q in Runs)
                    if (q != r && Math.Abs(q.Y - r.Y) <= 0.3 * r.Size && q.X > r.X && q.X - r.X <= 12 * r.Size && Regex.IsMatch(q.Text.Trim(), "^\\d+(?:/\\d+)?(?:\"|\u201d|\u2033|nch|inch)$"))
                        if (sz == null || q.X < sz.X) sz = q;
                if (sz == null) continue;
                gname = t0; gsize = sz.Text.Trim();
            }
            if (gname.Length > 40 || Regex.IsMatch(gname, @"^\d+(/\d+)?$")) continue;
            anchors.Add(r); anchorInfo.Add(new string[] { gname, gsize.Replace("nch", "\"").Replace("inch", "\"").Replace("\u201d", "\"").Replace("\u2033", "\"") });
        }
        // 由上到下排序
        for (int i = 0; i < anchors.Count; i++)
            for (int j = i + 1; j < anchors.Count; j++)
                if (anchors[j].Y > anchors[i].Y) { PdfRun t1 = anchors[i]; anchors[i] = anchors[j]; anchors[j] = t1; string[] t2 = anchorInfo[i]; anchorInfo[i] = anchorInfo[j]; anchorInfo[j] = t2; }

        Regex pfStrict = new Regex(@"^(-?\d+(?:\.\d+)?)\s*/\s*(\d+(?:\.\d+)?)$");
        Regex pfLoose = new Regex("(?<![\\d./])(-?\\d+(?:\\.\\d+)?)/(\\d+(?:\\.\\d+)?)(?![\\d./\"])");
        Regex chRe = new Regex(@"\b[A-Za-z]+\d+-SG-?\d+\b", RegexOptions.IgnoreCase);
        Regex codeRe = new Regex(@"^[A-Za-z0-9_\-\.]{6,}$");
        for (int k = 0; k < anchors.Count; k++)
        {
            PdfRun ar = anchors[k];
            double h = ar.Size, delta = 0.6 * h;
            double nextY = k + 1 < anchors.Count ? anchors[k + 1].Y + delta : double.MinValue;
            if (nextY < endY) nextY = endY;
            List<PdfRun> span = new List<PdfRun>();
            foreach (PdfRun q in Runs)
                if (q != ar && q.Y <= ar.Y + delta && q.Y > nextY && q.Y < topY) span.Add(q);
            span.Sort(delegate (PdfRun p, PdfRun q) { int c = q.Y.CompareTo(p.Y); return c != 0 ? c : p.X.CompareTo(q.X); });

            PdfGroup g = new PdfGroup(); g.Gas = GasAlias(anchorInfo[k][0]); g.PipeSize = anchorInfo[k][1];

            // 氣源點代碼:氣體名稱正下方、不含空白的一段文字
            foreach (PdfRun q in span)
            {
                string t = q.Text.Trim();
                if (q.Y > ar.Y - 0.5 * h || q.Y < ar.Y - 3.2 * h || Math.Abs(q.X - ar.X) > 9 * h) continue;
                if (!codeRe.IsMatch(t) || !Regex.IsMatch(t, "[0-9]") || t.IndexOfAny(new char[] { '-', '_' }) < 0 || chRe.IsMatch(t)) continue;
                g.Code = t; break;
            }
            // 壓力/流量:優先取跟氣體名稱同一列的,沒有就取最上面的
            PdfRun pfRun = null; Match pfM = null;
            foreach (int pass in new int[] { 0, 1 })
            {
                foreach (PdfRun q in span)
                {
                    if (pass == 0 && Math.Abs(q.Y - ar.Y) > 0.7 * h) continue;
                    string t = q.Text.Trim();
                    Match m = pfStrict.Match(t);
                    if (!m.Success) { MatchCollection mc = pfLoose.Matches(t); if (mc.Count > 0) m = mc[mc.Count - 1]; else m = null; }
                    if (m != null && m.Success) { pfRun = q; pfM = m; break; }
                }
                if (pfRun != null) break;
            }
            if (pfM != null) { g.Pressure = pfM.Groups[1].Value; g.Flow = pfM.Groups[2].Value; }
            // 同一組裡其他不同的壓力/流量 (不同腔體可能不一樣)
            List<string> alts = new List<string>();
            foreach (PdfRun q in span)
            {
                string t = q.Text.Trim();
                Match m = pfStrict.Match(t);
                if (!m.Success) { MatchCollection mc = pfLoose.Matches(t); m = mc.Count > 0 ? mc[mc.Count - 1] : null; }
                if (m == null || !m.Success) continue;
                string v = m.Groups[1].Value + "/" + m.Groups[2].Value;
                if (v != g.PF && !alts.Contains(v)) alts.Add(v);
            }
            g.PFAlt = string.Join(", ", alts.ToArray());
            // 樓層 (3F / 4F):同一列優先
            foreach (PdfRun q in span)
            {
                Match fl = Regex.Match(q.Text.Trim(), @"^(\d+F)$");
                if (fl.Success) { g.Floor = fl.Groups[1].Value; if (Math.Abs(q.Y - ar.Y) <= h) break; }
            }
            // 腔體:找第一個「XX01-SG-02」之類的編號,下一行文字是腔體名稱
            List<string> chNames = new List<string>();
            foreach (PdfRun cid in span)
            {
                Match ci = chRe.Match(cid.Text.Trim());
                if (!ci.Success) continue;
                if (g.ChamberId.Length == 0) g.ChamberId = ci.Value;
                PdfRun nm = null;
                foreach (PdfRun q in span)
                    if (q.Y < cid.Y - 0.3 * q.Size && q.Y > cid.Y - 4 * cid.Size && Math.Abs(q.X - cid.X) <= 3 * cid.Size && !chRe.IsMatch(q.Text.Trim()))
                        if (nm == null || q.Y > nm.Y) nm = q;
                if (nm == null) continue;
                string cn = Regex.Replace(nm.Text, @"\s+", " ").Trim();
                if (cn.Length > 0 && !Regex.IsMatch(cn, @"^\d+F$") && !chNames.Contains(cn)) chNames.Add(cn);
            }
            g.Chamber = MergeChambers(chNames); g.ChamberList = new List<string>(chNames);
            Groups.Add(g);
        }
        if (Groups.Count == 0) throw new Exception("沒有讀到任何氣體 (需要有『氣體名稱 管徑』例如 HF 1/4\" 這一行)。");
    }

    // 由 TUMs xlsx (SG 分頁) 建立「單線圖」資料:同一個 Take_Off_No 的氣源點,多個 Tool Chamber 合併成 CH-A,B,C;
    // 壓力 = Max / Min 挑大的 (kg/cm2);流量 = Peak / Min 挑大的 (LPM)
    public static PdfDrawing FromForm(SgForm f)
    {
        PdfDrawing d = new PdfDrawing();
        d.FileName = f.FileName;
        d.Tool = f.Tool.Length > 0 ? f.Tool : f.Pick("EQ Name", "LOCATION_ID");
        d.Odd = f.Pick("MiCAP ODD", "ODD");
        d.Dept = f.Pick("Area", "AREA/DEPT");
        d.Eq = f.Pick("Phase", "PHASE/EQ(K)");
        d.Pos = f.Pick("\u67f1\u4f4d");
        d.Bay = f.Pick("Bay ID", "BAY\u4f4d");
        d.Micap = f.Pick("Micap_id", "MICAP_ID");
        string loc = f.Pick("Location");
        if (loc.Length == 0) loc = Regex.Replace(f.Pick("\u5340\u57df"), "\u5340$", "");
        string[] lp = loc.Split(new char[] { ' ', '/' }, StringSplitOptions.RemoveEmptyEntries);
        d.AreaCode = lp.Length > 0 ? lp[0] : "";
        d.Floor = f.Pick("Floor");
        if (d.Floor.Length == 0 && lp.Length > 1 && Regex.IsMatch(lp[1], @"^L\d+$", RegexOptions.IgnoreCase)) d.Floor = lp[1];
        Dictionary<string, PdfGroup> byKey = new Dictionary<string, PdfGroup>();
        Dictionary<PdfGroup, List<string>> names = new Dictionary<PdfGroup, List<string>>();
        int uniq = 0;
        foreach (FormRow w in f.Rows)
        {
            if (w.Gas.Trim().Length == 0) continue;
            string key = w.TakeOff.Trim().Length > 0 ? w.TakeOff.Trim().ToUpperInvariant() + "|" + w.Gas.Trim().ToUpperInvariant() : "#" + (uniq++);
            PdfGroup g;
            string comp = Regex.Replace(w.Component ?? "", @"\s+", " ").Trim();
            string pf = w.Pressure + "/" + w.Flow;
            if (!byKey.TryGetValue(key, out g))
            {
                g = new PdfGroup(); g.Gas = GasAlias(w.Gas); g.PipeSize = w.Size.Trim().Length > 0 ? w.Size.Trim() + "\"" : "";
                g.Code = w.TakeOff.Trim(); g.ChamberId = w.TpocShort.Length > 0 ? w.TpocShort : w.Tpoc;
                g.Pressure = w.Pressure; g.Flow = w.Flow; g.Floor = FloorLabel(w.Floor);
                byKey[key] = g; names[g] = new List<string>(); d.Groups.Add(g);
            }
            else if (pf != g.PF && pf != "/" && !(g.PFAlt.Length > 0 && ("," + g.PFAlt.Replace(" ", "") + ",").Contains("," + pf + ",")))
                g.PFAlt = g.PFAlt.Length > 0 ? g.PFAlt + ", " + pf : pf;
            if (comp.Length > 0 && !names[g].Contains(comp)) names[g].Add(comp);
        }
        foreach (PdfGroup g in d.Groups) { g.Chamber = MergeChambers(names[g]); g.ChamberList = new List<string>(names[g]); }
        foreach (FormRow w in f.Lds)            // LDS 分頁的氣體 (例如 SiCl4) 也是單線圖上的氣源點
        {
            if (w.Gas.Trim().Length == 0) continue;
            PdfGroup g = new PdfGroup(); g.Gas = GasAlias(w.Gas); g.PipeSize = w.Size.Trim().Length > 0 ? w.Size.Trim() + "\"" : "";
            g.Code = w.TpocShort; g.ChamberId = w.TpocShort; g.Pressure = w.Pressure; g.Flow = w.Flow; g.Floor = FloorLabel(w.Floor);
            g.Chamber = Regex.Replace(w.Component ?? "", @"\s+", " ").Trim();
            d.Groups.Add(g);
        }
        if (d.Groups.Count == 0) throw new Exception("SG 分頁沒有可用的氣體資料。");
        return d;
    }

    // 表單樓層 L50 → 單線圖樓層 5F;L40 → 4F
    static string FloorLabel(string floor)
    {
        Match m = Regex.Match((floor ?? "").Trim(), @"^L(\d+)$", RegexOptions.IgnoreCase);
        if (!m.Success) return "";
        int n = int.Parse(m.Groups[1].Value);
        return (n % 10 == 0 ? n / 10 : n) + "F";
    }

    // 圖面上的氣體名稱 → Book 裡的名稱
    public static string GasAlias(string g)
    {
        string k = g.Trim();
        if (string.Equals(k, "PH2", StringComparison.OrdinalIgnoreCase)) return "AH2";
        return k;
    }

    // 開Tee有多個腔體:CH-A、CH-B、CH-C → CH-A,B,C
    public static string MergeChambers(List<string> names)
    {
        if (names.Count == 0) return "";
        if (names.Count == 1) return names[0];
        {   // PM1、PM2、PM3 → PM1,2,3
            string lp = null; List<string> nums = new List<string>(); bool okp = true;
            foreach (string n in names)
            {
                Match pm = Regex.Match(n.Trim(), @"^([A-Za-z]+)(\d+)$");
                if (!pm.Success || (lp != null && !string.Equals(lp, pm.Groups[1].Value, StringComparison.OrdinalIgnoreCase))) { okp = false; break; }
                lp = pm.Groups[1].Value; nums.Add(pm.Groups[2].Value);
            }
            if (okp && lp != null) return lp + nums[0] + "," + string.Join(",", nums.GetRange(1, nums.Count - 1).ToArray());
        }
        string prefix = null; List<string> tails = new List<string>();
        foreach (string n in names)
        {
            int i = Math.Max(n.LastIndexOf('-'), n.LastIndexOf(' '));
            if (i < 0 || i >= n.Length - 1) { prefix = null; tails = null; break; }
            string pf = n.Substring(0, i + 1);
            if (prefix == null) prefix = pf; else if (prefix != pf) { prefix = null; tails = null; break; }
            tails.Add(n.Substring(i + 1));
        }
        if (prefix != null && tails != null) return prefix + string.Join(",", tails.ToArray());
        // 只有中間一段不同:CH-A-H、CH-B-H → CH-A,B-H
        string[][] parts = new string[names.Count][];
        for (int i = 0; i < names.Count; i++) { parts[i] = names[i].Split(new char[] { '-' }); if (parts[i].Length != parts[0].Length) parts = null; if (parts == null) break; }
        if (parts != null)
        {
            int diff = -1; bool ok = true;
            for (int c = 0; c < parts[0].Length && ok; c++)
                for (int i = 1; i < parts.Length; i++)
                    if (parts[i][c] != parts[0][c]) { if (diff < 0 || diff == c) diff = c; else ok = false; }
            if (ok && diff >= 0)
            {
                List<string> vs = new List<string>();
                for (int i = 0; i < parts.Length; i++) vs.Add(parts[i][diff]);
                string[] outp = (string[])parts[0].Clone(); outp[diff] = string.Join(",", vs.ToArray());
                return string.Join("-", outp);
            }
        }
        return string.Join(",", names.ToArray());
    }

    // 標籤右邊同一列的第一段文字 (跳過冒號)
    string RightOf(string label)
    {
        foreach (PdfRun r in Runs)
        {
            if (r.Text.IndexOf(label, StringComparison.OrdinalIgnoreCase) < 0) continue;
            PdfRun best = null;
            foreach (PdfRun q in Runs)
            {
                if (q == r || Math.Abs(q.Y - r.Y) > 0.7 * r.Size || q.X <= r.X || q.X - r.X > 40 * r.Size) continue;
                string t = q.Text.Trim();
                if (t.Length < 2 || !Regex.IsMatch(t, "[A-Za-z0-9]")) continue;
                if (best == null || q.X < best.X) best = q;
            }
            if (best != null) return Regex.Replace(best.Text.Trim(), @"\s+", " ");
        }
        return "";
    }

    public List<string> GasNames()
    {
        List<string> l = new List<string>();
        foreach (PdfGroup g in Groups) { bool dup = false; foreach (string x in l) if (string.Equals(x, g.Gas, StringComparison.OrdinalIgnoreCase)) dup = true; if (!dup) l.Add(g.Gas); }
        return l;
    }
}

// ===== 介面風格 (暖色立體卡片 + 青綠色主色) =====
static class Ui
{
    public static readonly Color Bg = Color.FromArgb(0xEC, 0xE6, 0xDC), Card = Color.FromArgb(0xF4, 0xEF, 0xE7), Inset = Color.FromArgb(0xE4, 0xDD, 0xD1);
    public static readonly Color ShD = Color.FromArgb(0xD2, 0xC9, 0xBB), ShL = Color.FromArgb(0xFB, 0xF8, 0xF3);
    public static readonly Color Teal = Color.FromArgb(0x0E, 0x4E, 0x54), TealH = Color.FromArgb(0x16, 0x65, 0x6C), TealL = Color.FromArgb(0xD6, 0xE4, 0xE2);
    public static readonly Color Txt = Color.FromArgb(0x2C, 0x29, 0x25), Muted = Color.FromArgb(0x8A, 0x83, 0x79), Err = Color.FromArgb(0xB5, 0x40, 0x3A);
    public static readonly Color Line = Color.FromArgb(0xCF, 0xC6, 0xB8);

    public static System.Drawing.Drawing2D.GraphicsPath Round(Rectangle r, int rad)
    {
        System.Drawing.Drawing2D.GraphicsPath p = new System.Drawing.Drawing2D.GraphicsPath();
        int d = rad * 2;
        if (d > r.Height) d = r.Height;
        if (d > r.Width) d = r.Width;
        p.AddArc(r.X, r.Y, d, d, 180, 90);
        p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
        p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
        p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
        p.CloseFigure();
        return p;
    }

    public static Color ParentBg(Control c) { return c.Parent != null ? c.Parent.BackColor : Bg; }

    // 螢幕縮放倍率 (系統縮放 125% → 1.25);自繪控制項的尺寸都用 P() 換算
    public static float S = 1f;
    public static int P(int v) { return (int)Math.Round(v * S); }
}

// 圓角按鈕:主要動作用青綠色,其餘為淺色
class RoundButton : Button
{
    static readonly string[] PrimaryTexts = new string[] { "3. 先篩選一次", "篩選並找最近點", "寫入", "執行移動", "執行篩選", "寫入表單", "預排 → 供氣中" };
    bool hover, down;
    public bool Primary;
    public Color Tint = Color.Empty;      // 指定底色 (例如淡黃色的清除鈕)
    public int Arrow;      // 1 = ▲、2 = ▼:畫成置中的三角形

    public RoundButton()
    {
        FlatStyle = FlatStyle.Flat;
        FlatAppearance.BorderSize = 0;
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        Cursor = Cursors.Hand;
    }

    bool IsPrimary()
    {
        if (Primary) return true;
        foreach (string t in PrimaryTexts) if (Text == t) return true;
        return false;
    }

    protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
    protected override void OnMouseLeave(EventArgs e) { hover = false; down = false; Invalidate(); base.OnMouseLeave(e); }
    protected override void OnMouseDown(MouseEventArgs e) { down = true; Invalidate(); base.OnMouseDown(e); }
    protected override void OnMouseUp(MouseEventArgs e) { down = false; Invalidate(); base.OnMouseUp(e); }
    protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }

    protected override void OnPaint(PaintEventArgs e)
    {
        Graphics g = e.Graphics;
        g.Clear(Ui.ParentBg(this));
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        Rectangle r = new Rectangle(1, 1, Width - 3, Height - 3);
        bool pri = IsPrimary();
        Color fill, border, fore;
        if (!Enabled) { fill = Color.FromArgb(0xD5, 0xCE, 0xC3); border = fill; fore = Color.FromArgb(0xA3, 0x9C, 0x91); }
        else if (pri) { fill = down ? Ui.Teal : (hover ? Ui.TealH : Ui.Teal); border = fill; fore = Color.White; }
        else if (Tint != Color.Empty) { fill = down ? Color.FromArgb(0xF2, 0xE2, 0x9A) : (hover ? Color.FromArgb(0xFF, 0xF3, 0xB8) : Tint); border = Color.FromArgb(0xE3, 0xD0, 0x7A); fore = Ui.Txt; }
        else { fill = down ? Ui.Inset : (hover ? Color.White : Ui.Card); border = Ui.Line; fore = Ui.Txt; }
        using (System.Drawing.Drawing2D.GraphicsPath p = Ui.Round(r, 8))
        {
            using (SolidBrush b = new SolidBrush(fill)) g.FillPath(b, p);
            using (Pen pen = new Pen(border)) g.DrawPath(pen, p);
        }
        if (Arrow != 0)
        {
            float cx = (r.Left + r.Right) / 2f, cy = (r.Top + r.Bottom) / 2f, w = Math.Min(r.Width, r.Height) * 0.30f, h = w * 0.85f;
            PointF[] tri = Arrow == 1
                ? new PointF[] { new PointF(cx, cy - h), new PointF(cx - w, cy + h), new PointF(cx + w, cy + h) }
                : new PointF[] { new PointF(cx, cy + h), new PointF(cx - w, cy - h), new PointF(cx + w, cy - h) };
            using (SolidBrush ab = new SolidBrush(fore)) g.FillPolygon(ab, tri);
            return;
        }
        Font f = new Font(Font.FontFamily, Font.Size, pri ? FontStyle.Bold : FontStyle.Regular);
        TextRenderer.DrawText(g, Text, f, new Rectangle(0, 0, Width, Height), fore,
            TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine);
        f.Dispose();
    }
}

// 說明文字區:固定高度 (約 2 行),超過時用滑鼠滾輪捲動
class NoteBox : Control
{
    int scrollY;
    public NoteBox()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.Selectable, false);
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        TabStop = false;
        ForeColor = Color.DimGray;
        Font = new Font("Microsoft JhengHei UI", 8.5f);
    }
    const TextFormatFlags Fl = TextFormatFlags.WordBreak | TextFormatFlags.NoPadding | TextFormatFlags.Left | TextFormatFlags.Top;
    int TextH()
    {
        if (string.IsNullOrEmpty(Text)) return 0;
        return TextRenderer.MeasureText(Text, Font, new Size(Math.Max(10, Width), 100000), Fl).Height;
    }
    public override string Text { get { return base.Text; } set { base.Text = value; scrollY = 0; Invalidate(); } }
    protected override void OnForeColorChanged(EventArgs e) { Invalidate(); base.OnForeColorChanged(e); }
    protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); }
    protected override void OnMouseWheel(MouseEventArgs e)
    {
        int max = Math.Max(0, TextH() - Height);
        int lh = Math.Max(10, Font.Height);
        scrollY = Math.Max(0, Math.Min(max, scrollY - Math.Sign(e.Delta) * lh));
        Invalidate();
        base.OnMouseWheel(e);
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        e.Graphics.Clear(Ui.ParentBg(this));
        if (string.IsNullOrEmpty(Text)) return;
        int th = Math.Max(TextH(), Height);
        TextRenderer.DrawText(e.Graphics, Text, Font, new Rectangle(0, -scrollY, Width, th), ForeColor, Fl);
        int max = TextH() - Height;
        if (max > 0)     // 右側細捲軸提示
        {
            int bh = Math.Max(10, Height * Height / TextH());
            int by = (int)((Height - bh) * (scrollY / (float)max));
            using (SolidBrush b = new SolidBrush(Ui.Line)) e.Graphics.FillRectangle(b, Width - 3, by, 3, bh);
        }
    }
}

// 灰色提示列:{…} 括起來的字用綠色
class RichHint : Control
{
    public RichHint() { SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true); Font = new Font("Microsoft JhengHei UI", 8.5f); TabStop = false; }
    protected override void OnPaint(PaintEventArgs e)
    {
        e.Graphics.Clear(Ui.ParentBg(this));
        int x = 0;
        bool green = false;
        foreach (string part in Regex.Split(Text, @"(\{|\})"))
        {
            if (part == "{") { green = true; continue; }
            if (part == "}") { green = false; continue; }
            if (part.Length == 0) continue;
            TextFormatFlags fl = TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.Left | TextFormatFlags.VerticalCenter;
            Size sz = TextRenderer.MeasureText(e.Graphics, part, Font, new Size(10000, Height), fl);
            TextRenderer.DrawText(e.Graphics, part, Font, new Rectangle(x, 0, sz.Width + 2, Height), green ? Color.FromArgb(33, 115, 70) : Color.Gray, fl);
            x += sz.Width;
        }
    }
}

// 圓形打勾框 (樣式同上方步驟列的綠色圓)
class RoundCheck : CheckBox
{
    public RoundCheck()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        Cursor = Cursors.Hand;
    }
    int Box { get { return Ui.P(18); } }
    public override Size GetPreferredSize(Size proposedSize)
    {
        Size t = TextRenderer.MeasureText(Text, Font, new Size(10000, 1000), TextFormatFlags.NoPadding | TextFormatFlags.SingleLine);
        return new Size(Box + Ui.P(8) + t.Width + 2, Math.Max(Box, t.Height) + Ui.P(4));
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        Graphics g = e.Graphics;
        g.Clear(Ui.ParentBg(this));
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        int d = Box, y = (Height - d) / 2;
        Rectangle c = new Rectangle(1, y, d - 2, d - 2);
        Color fore = Enabled ? Ui.Txt : Ui.Muted;
        if (Checked)
        {
            using (SolidBrush b = new SolidBrush(Enabled ? Ui.Teal : Ui.Line)) g.FillEllipse(b, c);
            using (Pen p = new Pen(Color.White, Math.Max(2f, d / 9f)) { StartCap = System.Drawing.Drawing2D.LineCap.Round, EndCap = System.Drawing.Drawing2D.LineCap.Round, LineJoin = System.Drawing.Drawing2D.LineJoin.Round })
                g.DrawLines(p, new PointF[] { new PointF(c.Left + d * 0.24f, c.Top + d * 0.50f), new PointF(c.Left + d * 0.43f, c.Top + d * 0.67f), new PointF(c.Left + d * 0.74f, c.Top + d * 0.32f) });
        }
        else
        {
            using (SolidBrush b = new SolidBrush(Color.White)) g.FillEllipse(b, c);
            using (Pen p = new Pen(Enabled ? Ui.Teal : Ui.Line, 2)) g.DrawEllipse(p, c);
        }
        TextRenderer.DrawText(g, Text, Font, new Rectangle(d + Ui.P(8), 0, Width - d - Ui.P(8), Height), fore,
            TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.SingleLine);
    }
}

// 狀態橫幅:顏色依 ForeColor 判斷 (紅 = 錯誤、綠 = 完成、其他 = 提示)
class StatusBanner : Label
{
    public StatusBanner()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
    }
    protected override void OnTextChanged(EventArgs e) { Invalidate(); base.OnTextChanged(e); }
    protected override void OnForeColorChanged(EventArgs e) { Invalidate(); base.OnForeColorChanged(e); }

    protected override void OnPaint(PaintEventArgs e)
    {
        Graphics g = e.Graphics;
        g.Clear(Ui.ParentBg(this));
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        Color c = ForeColor;
        string icon = "i"; Color fill = Ui.TealL, accent = Ui.Teal, text = Ui.Txt;
        if (c.R > 160 && c.G < 100) { fill = Color.FromArgb(0xF7, 0xE4, 0xE1); accent = Ui.Err; icon = "!"; text = Color.FromArgb(0x7A, 0x2A, 0x26); }
        else if (c.G > 100 && c.R < 60) { icon = "\u2713"; }
        Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
        using (System.Drawing.Drawing2D.GraphicsPath p = Ui.Round(r, 10))
        {
            using (SolidBrush b = new SolidBrush(fill)) g.FillPath(b, p);
            using (Pen bp = new Pen(Color.FromArgb(0xC4, 0xD6, 0xD3))) { if (accent == Ui.Err) bp.Color = Color.FromArgb(0xE8, 0xC2, 0xBE); g.DrawPath(bp, p); }
        }
        Rectangle ic = new Rectangle(Ui.P(10), Ui.P(10), Ui.P(20), Ui.P(20));
        using (SolidBrush wb = new SolidBrush(accent)) g.FillEllipse(wb, ic);
        using (Font f = new Font("Microsoft JhengHei UI", 9f, FontStyle.Bold))
            TextRenderer.DrawText(g, icon, f, ic, Color.White, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        using (Font tf = new Font("Microsoft JhengHei UI", 9f))
            TextRenderer.DrawText(g, Text, tf, new Rectangle(Ui.P(38), Ui.P(6), Width - Ui.P(48), Height - Ui.P(10)), text,
                TextFormatFlags.WordBreak | TextFormatFlags.Left | TextFormatFlags.Top | TextFormatFlags.EndEllipsis);
    }
}

// 圓角下拉選單:在原生下拉選單畫完後,疊上圓角外框與箭頭
class RoundCombo : ComboBox
{
    public RoundCombo()
    {
        FlatStyle = FlatStyle.Standard;
        GotFocus += delegate { Invalidate(); };
        LostFocus += delegate { Invalidate(); };
        MouseEnter += delegate { Invalidate(); };
        MouseLeave += delegate { Invalidate(); };
    }
    // 只有「純下拉」(DropDownList) 自己畫;可輸入的下拉保留原生文字框,用舊的覆蓋方式
    void ApplyPaintStyle()
    {
        bool own = DropDownStyle == ComboBoxStyle.DropDownList;
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, own);
    }
    protected override void OnDropDownStyleChanged(EventArgs e) { base.OnDropDownStyleChanged(e); ApplyPaintStyle(); }
    [System.Runtime.InteropServices.DllImport("uxtheme.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
    static extern int SetWindowTheme(IntPtr hWnd, string appName, string idList);
    protected override void OnHandleCreated(EventArgs e)
    {
        ApplyPaintStyle(); base.OnHandleCreated(e);
        // 可輸入的下拉:關掉 Windows 主題繪製,滑鼠移過去就不會有原生的「反白」重畫 (那就是閃爍的來源);外觀由下面的 Overlay 畫成圓角樣式
        if (DropDownStyle != ComboBoxStyle.DropDownList) { try { SetWindowTheme(Handle, "", ""); } catch (Exception) { } }
    }
    protected override void WndProc(ref Message m)
    {
        base.WndProc(ref m);
        if (DropDownStyle != ComboBoxStyle.DropDownList && (m.Msg == 0x000F || m.Msg == 0x0014)) { try { Overlay(); } catch (Exception) { } }
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        if (DropDownStyle != ComboBoxStyle.DropDownList) { base.OnPaint(e); return; }
        // 整個控制項自己畫在緩衝區再一次貼上,滑鼠移過去時不會閃爍
        Graphics g = e.Graphics;
        Color back = Enabled ? Color.White : Ui.Inset;
        g.Clear(Ui.ParentBg(this));
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
        using (System.Drawing.Drawing2D.GraphicsPath p = Ui.Round(r, 5))
        {
            using (SolidBrush bb = new SolidBrush(back)) g.FillPath(bb, p);
            using (Pen pen = new Pen(Focused || DroppedDown ? Ui.Teal : Ui.Line)) g.DrawPath(pen, p);
        }
        int bw = SystemInformation.VerticalScrollBarWidth;
        string txt = SelectedItem != null ? GetItemText(SelectedItem) : Text;
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.Default;
        TextRenderer.DrawText(g, txt ?? "", Font, new Rectangle(7, 1, Math.Max(1, Width - bw - 12), Height - 2), Enabled ? Ui.Txt : Ui.Muted,
            TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.EndEllipsis);
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        int cx = Width - bw / 2 - 3, cy = Height / 2;
        using (Pen ap = new Pen(Enabled ? Ui.Muted : Ui.Line, 1.6f))
        {
            ap.StartCap = System.Drawing.Drawing2D.LineCap.Round; ap.EndCap = System.Drawing.Drawing2D.LineCap.Round;
            g.DrawLines(ap, new Point[] { new Point(cx - 4, cy - 2), new Point(cx, cy + 2), new Point(cx + 4, cy - 2) });
        }
    }
    protected override void OnSelectedIndexChanged(EventArgs e) { base.OnSelectedIndexChanged(e); Invalidate(); }
    protected override void OnTextChanged(EventArgs e) { base.OnTextChanged(e); Invalidate(); }
    protected override void OnEnabledChanged(EventArgs e) { base.OnEnabledChanged(e); Invalidate(); }
    void Overlay()
    {
        if (Width < 30 || Height < 14) return;
        Color back = Enabled ? Color.White : Ui.Inset;
        using (Graphics g = Graphics.FromHwnd(Handle))
        {
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
            int bw = SystemInformation.VerticalScrollBarWidth;
            // 右邊按鈕區改成同底色 + 箭頭
            using (SolidBrush bb = new SolidBrush(back)) g.FillRectangle(bb, Width - bw - 2, 2, bw, Height - 4);
            // 內側 2px 原生邊框蓋成底色
            using (Pen ip = new Pen(back, 2)) g.DrawRectangle(ip, 1, 1, Width - 3, Height - 3);
            // 圓角外的四個角塗回背景色
            using (System.Drawing.Drawing2D.GraphicsPath p = Ui.Round(r, 5))
            {
                Region outside = new Region(new Rectangle(0, 0, Width, Height));
                outside.Exclude(p);
                using (SolidBrush pb = new SolidBrush(Ui.ParentBg(this))) g.FillRegion(pb, outside);
                outside.Dispose();
                using (Pen pen = new Pen(Focused ? Ui.Teal : Ui.Line)) g.DrawPath(pen, p);
            }
            int cx = Width - bw / 2 - 3, cy = Height / 2;
            using (Pen ap = new Pen(Enabled ? Ui.Muted : Ui.Line, 1.6f))
            {
                ap.StartCap = System.Drawing.Drawing2D.LineCap.Round; ap.EndCap = System.Drawing.Drawing2D.LineCap.Round;
                g.DrawLines(ap, new Point[] { new Point(cx - 4, cy - 2), new Point(cx, cy + 2), new Point(cx + 4, cy - 2) });
            }
        }
    }
}

// 圓角外框:把文字框 / 清單包起來,畫成圓角淺色框
class RoundBox : Control
{
    public Control Inner;
    public static int BoxH = 28;
    bool focus;
    public void Relayout(int h)
    {
        TextBox tb = Inner as TextBox;
        if (tb == null || tb.Multiline) return;
        Height = h;
        Inner.Location = new Point(Ui.P(9), Math.Max(0, (Height - Inner.Height) / 2));
        Invalidate();
    }
    Color origBack;
    public static Control Box(Control inner)
    {
        RoundBox rb = new RoundBox(inner);
        return rb;
    }
    public static void WrapChildren(Control parent)
    {
        List<Control> list = new List<Control>();
        foreach (Control c in parent.Controls)
            if (c is TextBox || c is ListView || c is ListBox) list.Add(c);
        foreach (Control c in list)
        {
            parent.Controls.Remove(c);
            parent.Controls.Add(new RoundBox(c));
        }
    }
    RoundBox(Control inner)
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        TabStop = false;
        Inner = inner;
        origBack = inner.BackColor;
        Bounds = inner.Bounds;
        TextBox tb = inner as TextBox;
        if (tb != null && !tb.Multiline) Height = BoxH;
        ListView lv = inner as ListView;
        ListBox lb = inner as ListBox;
        if (tb != null) tb.BorderStyle = BorderStyle.None;
        if (lv != null) { lv.BorderStyle = BorderStyle.None; lv.GridLines = false; lv.HeaderStyle = ColumnHeaderStyle.Nonclickable; }
        if (lb != null) lb.BorderStyle = BorderStyle.None;
        Controls.Add(inner);
        if (tb != null && !tb.Multiline)
        {
            inner.Width = Width - 18;
            inner.Location = new Point(9, Math.Max(0, (Height - inner.Height) / 2));
            inner.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top;
        }
        else
        {
            inner.Location = new Point(6, 5);
            inner.Size = new Size(Width - 12, Height - 10);
            inner.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top | AnchorStyles.Bottom;
        }
        inner.GotFocus += delegate { focus = true; Invalidate(); };
        inner.LostFocus += delegate { focus = false; Invalidate(); };
        inner.BackColorChanged += delegate { Invalidate(); };
        inner.EnabledChanged += delegate { inner.BackColor = inner.Enabled ? origBack : Ui.Inset; Invalidate(); };
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        Graphics g = e.Graphics;
        g.Clear(Ui.ParentBg(this));
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
        using (System.Drawing.Drawing2D.GraphicsPath p = Ui.Round(r, Inner is TextBox && !((TextBox)Inner).Multiline ? 5 : 6))
        {
            using (SolidBrush b = new SolidBrush(Inner.BackColor)) g.FillPath(b, p);
            using (Pen pen = new Pen(focus ? Ui.Teal : Ui.Line)) g.DrawPath(pen, p);
        }
    }
}

// 分頁控制項:把標籤列右邊多出來的空白塗成底色
class TabControlEx : TabControl
{
    protected override void WndProc(ref Message m)
    {
        base.WndProc(ref m);
        if (m.Msg == 0x000F && TabCount > 0)
        {
            try
            {
                Rectangle last = GetTabRect(TabCount - 1);
                using (Graphics g = Graphics.FromHwnd(Handle))
                using (SolidBrush b = new SolidBrush(Ui.Bg))
                {
                    g.FillRectangle(b, last.Right, 0, Width - last.Right, last.Bottom + 1);
                    Rectangle dr = DisplayRectangle;   // 去掉分頁外框的立體陰影線
                    g.FillRectangle(b, 0, last.Bottom, Width, dr.Top - last.Bottom);
                    g.FillRectangle(b, 0, dr.Top, dr.Left, Height - dr.Top);
                    g.FillRectangle(b, dr.Right, dr.Top, Width - dr.Right, Height - dr.Top);
                    g.FillRectangle(b, 0, dr.Bottom, Width, Height - dr.Bottom);
                }
            }
            catch (Exception) { }
        }
    }
}

// 拖放卡片:拖 PDF 進視窗,或點一下選擇檔案
class DropCard : Control
{
    public string Title = "拖曳 TUMs xlsx 到這裡,或點擊選擇", Hint = "TUMs xlsx (讀取 SG 分頁)", FileName = "", Badge = "XLS", DoneHint = "已匯入,可再拖入或點擊更換檔案";
    bool hover;
    public DropCard()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
        Cursor = Cursors.Hand;
    }
    protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
    protected override void OnMouseLeave(EventArgs e) { hover = false; Invalidate(); base.OnMouseLeave(e); }

    protected override void OnPaint(PaintEventArgs e)
    {
        Graphics g = e.Graphics;
        g.Clear(Ui.ParentBg(this));
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        Rectangle card = new Rectangle(1, 1, Width - 3, Height - 3);
        Rectangle inner = new Rectangle(card.X + 2, card.Y + 2, card.Width - 4, card.Height - 4);
        int bsz = Ui.P(34);
        using (System.Drawing.Drawing2D.GraphicsPath ip = Ui.Round(inner, 10))
        {
            using (SolidBrush ib = new SolidBrush(FileName.Length > 0 ? Color.FromArgb(0xE8, 0xEF, 0xE9) : (hover ? Ui.TealL : Ui.Card))) g.FillPath(ib, ip);
            using (Pen dp = new Pen(FileName.Length > 0 ? Color.FromArgb(0xA7, 0xC0, 0xAC) : (hover ? Ui.Teal : Color.FromArgb(0xBD, 0xB3, 0xA4))))
            { dp.DashStyle = System.Drawing.Drawing2D.DashStyle.Dash; g.DrawPath(dp, ip); }
        }
        Rectangle badge = new Rectangle(inner.X + Ui.P(12), inner.Y + (inner.Height - bsz) / 2, bsz, bsz);
        using (System.Drawing.Drawing2D.GraphicsPath bp = Ui.Round(badge, 8))
        using (SolidBrush bb = new SolidBrush(FileName.Length > 0 ? Ui.Teal : Color.FromArgb(0xD9, 0xD1, 0xC4))) g.FillPath(bb, bp);
        using (Font bf = new Font("Microsoft JhengHei UI", 8.5f, FontStyle.Bold))
            TextRenderer.DrawText(g, Badge, bf, badge, FileName.Length > 0 ? Color.White : Ui.Txt, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        string t1 = FileName.Length > 0 ? "✔ " + FileName : Title;
        string t2 = FileName.Length > 0 ? DoneHint : Hint;
        using (Font f1 = new Font("Microsoft JhengHei UI", 10f, FontStyle.Bold))
            TextRenderer.DrawText(g, t1, f1, new Rectangle(badge.Right + Ui.P(10), inner.Y + Ui.P(8), inner.Right - badge.Right - Ui.P(16), Ui.P(22)), Ui.Txt,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine);
        using (Font f2 = new Font("Microsoft JhengHei UI", 8.5f))
            TextRenderer.DrawText(g, t2, f2, new Rectangle(badge.Right + Ui.P(10), inner.Y + Ui.P(32), inner.Right - badge.Right - Ui.P(16), Ui.P(20)), Ui.Muted,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine);
    }
}

// 步驟列:單線圖 → 篩選 → 自動填寫
class StepBar : Control
{
    public static readonly string[] Steps = new string[] { "篩選填寫", "機台點位資訊", "表單填入" };
    public int Current = -1;
    public bool[] Done = new bool[3];
    public event Action<int> StepClicked;

    public StepBar()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        Cursor = Cursors.Hand;
    }

    int StepWidth() { return Math.Max(1, Width / Steps.Length); }      // 5 個步驟平均分配寬度,間距一致

    protected override void OnMouseClick(MouseEventArgs e)
    {
        int i = e.X / StepWidth();
        if (i >= 0 && i < Steps.Length && StepClicked != null) StepClicked(i);
        base.OnMouseClick(e);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        Graphics g = e.Graphics;
        g.Clear(Ui.ParentBg(this));
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        int w = StepWidth(), cy = Height / 2;
        for (int i = 0; i < Steps.Length; i++)
        {
            int x = i * w + Ui.P(2);
            bool cur = i == Current, done = Done[i];
            if (i > 0)
                using (Pen lp = new Pen(done || Done[i - 1] ? Ui.Teal : Ui.Line, 2)) g.DrawLine(lp, x - Ui.P(7), cy, x - Ui.P(1), cy);
            Rectangle c = new Rectangle(x, cy - Ui.P(9), Ui.P(18), Ui.P(18));
            if (done || cur)
            {
                using (SolidBrush b = new SolidBrush(done ? Ui.Teal : Color.White)) g.FillEllipse(b, c);
                using (Pen p = new Pen(Ui.Teal, 2)) g.DrawEllipse(p, c);
            }
            else
            {
                using (SolidBrush b = new SolidBrush(Ui.Card)) g.FillEllipse(b, c);
                using (Pen p = new Pen(Ui.Line, 2)) g.DrawEllipse(p, c);
            }
            using (Font f = new Font("Microsoft JhengHei UI", 8f, FontStyle.Bold))
                TextRenderer.DrawText(g, done ? "✓" : (i + 1).ToString(), f, c, done ? Color.White : (cur ? Ui.Teal : Ui.Muted),
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
            using (Font f = new Font("Microsoft JhengHei UI", 8.5f, cur ? FontStyle.Bold : FontStyle.Regular))
                TextRenderer.DrawText(g, Steps[i], f, new Rectangle(c.Right + Ui.P(3), 0, w - Ui.P(24), Height), cur ? Ui.Txt : Ui.Muted,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        }
    }
}

// ===== 客戶表單 xlsx 讀取 (SG 分頁) =====
class FormRow
{
    public int Row;
    public string Gas = "", Tpoc = "", TpocShort = "", Component = "", Unit = "", Size = "", TakeOff = "", Floor = "";
    public string Pressure = "", Flow = "";          // 已換算成 kg/cm2、LPM 的文字
    public double P = double.NaN, F = double.NaN;
}

class SgForm
{
    public string FileName = "", Tool = "", Path = "";
    public int TakeCol;
    public List<FormRow> Rows = new List<FormRow>();
    public List<FormRow> Lds = new List<FormRow>();      // LDS 分頁 (單線圖上也會畫成氣源點,例如 SiCl4)
    public Dictionary<string, string> Info = new Dictionary<string, string>();     // 圖框 / Component 頁的「標籤 -> 內容」 (標籤已正規化)
    public string Pick(params string[] keys)
    {
        foreach (string k in keys) { string v; if (Info.TryGetValue(N(k), out v) && v.Length > 0) return v; }
        return "";
    }

    public static string N(string s)
    {
        StringBuilder sb = new StringBuilder();
        foreach (char ch in (s ?? "")) if (char.IsLetterOrDigit(ch)) sb.Append(char.ToLowerInvariant(ch));
        return sb.ToString();
    }

    // 檔案被 Excel 開著時也能讀
    public static byte[] ReadAllShared(string path)
    {
        using (System.IO.FileStream fs = new System.IO.FileStream(path, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.ReadWrite | System.IO.FileShare.Delete))
        using (System.IO.MemoryStream ms = new System.IO.MemoryStream())
        {
            byte[] buf = new byte[65536]; int r;
            while ((r = fs.Read(buf, 0, buf.Length)) > 0) ms.Write(buf, 0, r);
            return ms.ToArray();
        }
    }

    // 簡易 zip 讀取 (xlsx 就是 zip)
    public static Dictionary<string, byte[]> ReadZip(string path)
    {
        byte[] b = ReadAllShared(path);
        int eocd = -1;
        for (int i = b.Length - 22; i >= Math.Max(0, b.Length - 65600); i--)
            if (b[i] == 0x50 && b[i + 1] == 0x4B && b[i + 2] == 5 && b[i + 3] == 6) { eocd = i; break; }
        if (eocd < 0) throw new Exception("不是有效的 xlsx 檔。");
        int count = BitConverter.ToUInt16(b, eocd + 10);
        int pos = (int)BitConverter.ToUInt32(b, eocd + 16);
        Dictionary<string, byte[]> d = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        for (int k = 0; k < count; k++)
        {
            if (BitConverter.ToUInt32(b, pos) != 0x02014B50) break;
            int method = BitConverter.ToUInt16(b, pos + 10);
            int csz = (int)BitConverter.ToUInt32(b, pos + 20);
            int nl = BitConverter.ToUInt16(b, pos + 28), el = BitConverter.ToUInt16(b, pos + 30), cl = BitConverter.ToUInt16(b, pos + 32);
            int lo = (int)BitConverter.ToUInt32(b, pos + 42);
            string name = Encoding.UTF8.GetString(b, pos + 46, nl);
            pos += 46 + nl + el + cl;
            if (!(name.StartsWith("xl/worksheets/") || name == "xl/workbook.xml" || name == "xl/_rels/workbook.xml.rels" || name == "xl/sharedStrings.xml" || name == "xl/styles.xml" || name.StartsWith("xl/theme/"))) continue;
            int ds = lo + 30 + BitConverter.ToUInt16(b, lo + 26) + BitConverter.ToUInt16(b, lo + 28);
            byte[] data;
            if (method == 0) { data = new byte[csz]; Array.Copy(b, ds, data, 0, csz); }
            else if (method == 8)
            {
                using (System.IO.MemoryStream ms = new System.IO.MemoryStream(b, ds, csz))
                using (System.IO.Compression.DeflateStream df = new System.IO.Compression.DeflateStream(ms, System.IO.Compression.CompressionMode.Decompress))
                using (System.IO.MemoryStream o = new System.IO.MemoryStream())
                {
                    byte[] buf = new byte[65536]; int r;
                    while ((r = df.Read(buf, 0, buf.Length)) > 0) o.Write(buf, 0, r);
                    data = o.ToArray();
                }
            }
            else continue;
            d[name] = data;
        }
        return d;
    }

    public static System.Xml.XmlDocument Xml(byte[] data)
    {
        System.Xml.XmlDocument x = new System.Xml.XmlDocument();
        using (System.IO.MemoryStream ms = new System.IO.MemoryStream(data)) x.Load(ms);
        return x;
    }

    public static int ColNum(string s)
    {
        int n = 0;
        foreach (char ch in s) { if (ch < 'A' || ch > 'Z') break; n = n * 26 + (ch - 'A' + 1); }
        return n;
    }

    // 讀整張工作表成 {row*100000+col → 文字}
    static Dictionary<long, string> ReadSheet(Dictionary<string, byte[]> z, List<string> ss, string sheetName)
    {
        System.Xml.XmlDocument wb = Xml(z["xl/workbook.xml"]);
        string rid = null;
        foreach (System.Xml.XmlNode n in wb.GetElementsByTagName("sheet"))
            if (N(((System.Xml.XmlElement)n).GetAttribute("name")) == N(sheetName))
                foreach (System.Xml.XmlAttribute a in n.Attributes) if (a.LocalName == "id") rid = a.Value;
        if (rid == null) return null;
        string target = null;
        System.Xml.XmlDocument rels = Xml(z["xl/_rels/workbook.xml.rels"]);
        foreach (System.Xml.XmlNode n in rels.GetElementsByTagName("Relationship"))
            if (((System.Xml.XmlElement)n).GetAttribute("Id") == rid) target = ((System.Xml.XmlElement)n).GetAttribute("Target");
        if (target == null) return null;
        target = target.TrimStart(new char[] { '/' });
        if (!target.StartsWith("xl/")) target = "xl/" + target;
        if (!z.ContainsKey(target)) return null;
        Dictionary<long, string> cells = new Dictionary<long, string>();
        System.Xml.XmlDocument sh = Xml(z[target]);
        foreach (System.Xml.XmlNode c in sh.GetElementsByTagName("c"))
        {
            string r = ((System.Xml.XmlElement)c).GetAttribute("r");
            if (r.Length == 0) continue;
            int i = 0; while (i < r.Length && char.IsLetter(r[i])) i++;
            int col = ColNum(r.Substring(0, i)), row;
            if (!int.TryParse(r.Substring(i), out row)) continue;
            string t = ((System.Xml.XmlElement)c).GetAttribute("t"), v = null;
            foreach (System.Xml.XmlNode ch in c.ChildNodes)
            {
                if (ch.LocalName == "v") v = ch.InnerText;
                else if (ch.LocalName == "is") v = ch.InnerText;
            }
            if (v == null) continue;
            if (t == "s") { int si; v = int.TryParse(v, out si) && si >= 0 && si < ss.Count ? ss[si] : ""; }
            v = v.Trim();
            if (v.Length > 0) cells[row * 100000L + col] = v;
        }
        return cells;
    }

    static string Get(Dictionary<long, string> d, int row, int col)
    { string v; return d.TryGetValue(row * 100000L + col, out v) ? v : ""; }

    static double Num(string s)
    { double v; return double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out v) ? v : double.NaN; }

    public static double PressureKg(double v, string unit)
    {
        string u = N(unit);
        if (u.Contains("mpa")) return v * 10.1972;
        if (u.Contains("kpa")) return v * 0.0101972;
        if (u.Contains("bar")) return v * 1.01972;
        if (u.Contains("psi")) return v * 0.070307;
        if (u.Contains("pa") && !u.Contains("kpa") && !u.Contains("mpa")) return v * 0.0000101972;
        return v;
    }

    public static double FlowLpm(double v, string unit)
    {
        string u = N(unit);
        if (u.Contains("sccm") || u.Contains("ccm")) return v / 1000.0;
        if (u.Contains("cmh") || u.Contains("m3h")) return v * 1000.0 / 60.0;
        if (u.Contains("slm") || u.Contains("lpm") || u.Contains("lmin")) return v;
        if (u == "ml" || u.Contains("mlmin") || u.Contains("cc")) return v / 1000.0;
        return v;
    }

    public static string Fmt(double v) { return double.IsNaN(v) ? "" : Math.Round(v, 2).ToString("0.##", CultureInfo.InvariantCulture); }


    // ---------- 寫回 xlsx (改 zip 裡的工作表 XML,其餘原封不動) ----------
    class RawEntry { public string Name; public int Flags, Method, Time, Date; public uint Crc; public byte[] Data; public int USize; }

    static List<RawEntry> ReadRaw(byte[] b)
    {
        int eocd = -1;
        for (int i = b.Length - 22; i >= Math.Max(0, b.Length - 65600); i--)
            if (b[i] == 0x50 && b[i + 1] == 0x4B && b[i + 2] == 5 && b[i + 3] == 6) { eocd = i; break; }
        if (eocd < 0) throw new Exception("不是有效的 xlsx 檔。");
        int count = BitConverter.ToUInt16(b, eocd + 10);
        int pos = (int)BitConverter.ToUInt32(b, eocd + 16);
        List<RawEntry> list = new List<RawEntry>();
        for (int k = 0; k < count; k++)
        {
            if (BitConverter.ToUInt32(b, pos) != 0x02014B50) break;
            RawEntry e = new RawEntry();
            e.Flags = BitConverter.ToUInt16(b, pos + 8); e.Method = BitConverter.ToUInt16(b, pos + 10);
            e.Time = BitConverter.ToUInt16(b, pos + 12); e.Date = BitConverter.ToUInt16(b, pos + 14);
            e.Crc = BitConverter.ToUInt32(b, pos + 16);
            int csz = (int)BitConverter.ToUInt32(b, pos + 20); e.USize = (int)BitConverter.ToUInt32(b, pos + 24);
            int nl = BitConverter.ToUInt16(b, pos + 28), el = BitConverter.ToUInt16(b, pos + 30), cl = BitConverter.ToUInt16(b, pos + 32);
            int lo = (int)BitConverter.ToUInt32(b, pos + 42);
            e.Name = Encoding.UTF8.GetString(b, pos + 46, nl);
            pos += 46 + nl + el + cl;
            int ds = lo + 30 + BitConverter.ToUInt16(b, lo + 26) + BitConverter.ToUInt16(b, lo + 28);
            e.Data = new byte[csz];
            Array.Copy(b, ds, e.Data, 0, csz);
            list.Add(e);
        }
        return list;
    }

    static byte[] Inflate(RawEntry e)
    {
        if (e.Method == 0) return e.Data;
        using (System.IO.MemoryStream ms = new System.IO.MemoryStream(e.Data))
        using (System.IO.Compression.DeflateStream df = new System.IO.Compression.DeflateStream(ms, System.IO.Compression.CompressionMode.Decompress))
        using (System.IO.MemoryStream o = new System.IO.MemoryStream())
        {
            byte[] buf = new byte[65536]; int r;
            while ((r = df.Read(buf, 0, buf.Length)) > 0) o.Write(buf, 0, r);
            return o.ToArray();
        }
    }

    static uint[] crcTable;
    static uint Crc32(byte[] d)
    {
        if (crcTable == null)
        {
            crcTable = new uint[256];
            for (uint i = 0; i < 256; i++)
            {
                uint c = i;
                for (int k = 0; k < 8; k++) c = (c & 1) != 0 ? 0xEDB88320u ^ (c >> 1) : c >> 1;
                crcTable[i] = c;
            }
        }
        uint crc = 0xFFFFFFFFu;
        foreach (byte x in d) crc = crcTable[(crc ^ x) & 0xFF] ^ (crc >> 8);
        return crc ^ 0xFFFFFFFFu;
    }

    static string ColName(int n)
    {
        string s = "";
        while (n > 0) { int m = (n - 1) % 26; s = (char)('A' + m) + s; n = (n - 1) / 26; }
        return s;
    }

    public static string SheetPathOf(Dictionary<string, byte[]> z, string sheetName)
    {
        System.Xml.XmlDocument wb = Xml(z["xl/workbook.xml"]);
        string rid = null;
        foreach (System.Xml.XmlNode n in wb.GetElementsByTagName("sheet"))
            if (N(((System.Xml.XmlElement)n).GetAttribute("name")) == N(sheetName))
                foreach (System.Xml.XmlAttribute a in n.Attributes) if (a.LocalName == "id") rid = a.Value;
        if (rid == null) throw new Exception("找不到 " + sheetName + " 分頁。");
        string target = null;
        System.Xml.XmlDocument rels = Xml(z["xl/_rels/workbook.xml.rels"]);
        foreach (System.Xml.XmlNode n in rels.GetElementsByTagName("Relationship"))
            if (((System.Xml.XmlElement)n).GetAttribute("Id") == rid) target = ((System.Xml.XmlElement)n).GetAttribute("Target");
        if (target == null) throw new Exception("找不到 " + sheetName + " 分頁的檔案。");
        target = target.TrimStart(new char[] { '/' });
        return target.StartsWith("xl/") ? target : "xl/" + target;
    }

    // 把 {列號 → 文字} 寫進指定欄 (字串直接放在儲存格裡),直接覆蓋原檔
    public static string WriteCells(string path, string sheetName, int col, Dictionary<int, string> vals)
    {
        List<RawEntry> es = ReadRaw(ReadAllShared(path));
        Dictionary<string, byte[]> z = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        foreach (RawEntry e in es) if (e.Name == "xl/workbook.xml" || e.Name == "xl/_rels/workbook.xml.rels") z[e.Name] = Inflate(e);
        string sp = SheetPathOf(z, sheetName);
        RawEntry t = null;
        foreach (RawEntry e in es) if (string.Equals(e.Name, sp, StringComparison.OrdinalIgnoreCase)) t = e;
        if (t == null) throw new Exception("找不到工作表檔案。");
        System.Xml.XmlDocument doc = Xml(Inflate(t));
        string ns = doc.DocumentElement.NamespaceURI;
        System.Xml.XmlNode sd = null;
        foreach (System.Xml.XmlNode n in doc.GetElementsByTagName("sheetData")) sd = n;
        if (sd == null) throw new Exception("工作表格式不符。");
        string cn = ColName(col);
        foreach (KeyValuePair<int, string> kv in vals)
        {
            System.Xml.XmlElement row = null;
            foreach (System.Xml.XmlNode n in sd.ChildNodes)
            {
                System.Xml.XmlElement re = n as System.Xml.XmlElement;
                if (re != null && re.LocalName == "row" && re.GetAttribute("r") == kv.Key.ToString()) { row = re; break; }
            }
            if (row == null)
            {
                row = doc.CreateElement("row", ns); row.SetAttribute("r", kv.Key.ToString());
                System.Xml.XmlNode before = null;
                foreach (System.Xml.XmlNode n in sd.ChildNodes)
                {
                    System.Xml.XmlElement re = n as System.Xml.XmlElement; int rn;
                    if (re != null && int.TryParse(re.GetAttribute("r"), out rn) && rn > kv.Key) { before = n; break; }
                }
                if (before != null) sd.InsertBefore(row, before); else sd.AppendChild(row);
            }
            string addr = cn + kv.Key;
            System.Xml.XmlElement cell = null; System.Xml.XmlNode bf = null;
            foreach (System.Xml.XmlNode n in row.ChildNodes)
            {
                System.Xml.XmlElement ce = n as System.Xml.XmlElement;
                if (ce == null) continue;
                string r = ce.GetAttribute("r");
                if (r == addr) { cell = ce; break; }
                int i = 0; while (i < r.Length && char.IsLetter(r[i])) i++;
                if (bf == null && ColNum(r.Substring(0, i)) > col) bf = n;
            }
            if (cell == null)
            {
                cell = doc.CreateElement("c", ns); cell.SetAttribute("r", addr);
                if (bf != null) row.InsertBefore(cell, bf); else row.AppendChild(cell);
            }
            while (cell.HasChildNodes) cell.RemoveChild(cell.FirstChild);
            cell.SetAttribute("t", "inlineStr");
            System.Xml.XmlElement isEl = doc.CreateElement("is", ns);
            System.Xml.XmlElement tEl = doc.CreateElement("t", ns);
            tEl.SetAttribute("space", "http://www.w3.org/XML/1998/namespace", "preserve");
            tEl.InnerText = kv.Value;
            isEl.AppendChild(tEl); cell.AppendChild(isEl);
        }
        byte[] nd;
        using (System.IO.MemoryStream ms = new System.IO.MemoryStream())
        {
            System.Xml.XmlWriterSettings st = new System.Xml.XmlWriterSettings();
            st.Encoding = new UTF8Encoding(false);
            using (System.Xml.XmlWriter w = System.Xml.XmlWriter.Create(ms, st)) doc.Save(w);
            nd = ms.ToArray();
        }
        using (System.IO.MemoryStream o = new System.IO.MemoryStream())
        {
            using (System.IO.Compression.DeflateStream df = new System.IO.Compression.DeflateStream(o, System.IO.Compression.CompressionMode.Compress, true))
                df.Write(nd, 0, nd.Length);
            t.Data = o.ToArray();
        }
        t.Method = 8; t.Crc = Crc32(nd); t.USize = nd.Length;

        string tmp = path + ".tmp";
        using (System.IO.FileStream fs = new System.IO.FileStream(tmp, System.IO.FileMode.Create))
        {
            List<int> offs = new List<int>();
            foreach (RawEntry e in es)
            {
                offs.Add((int)fs.Position);
                byte[] nm = Encoding.UTF8.GetBytes(e.Name);
                int fl = (e.Flags & ~8) | 0x800;
                WU32(fs, 0x04034B50); WU16(fs, 20); WU16(fs, fl); WU16(fs, e.Method); WU16(fs, e.Time); WU16(fs, e.Date);
                WU32(fs, e.Crc); WU32(fs, (uint)e.Data.Length); WU32(fs, (uint)e.USize); WU16(fs, nm.Length); WU16(fs, 0);
                fs.Write(nm, 0, nm.Length); fs.Write(e.Data, 0, e.Data.Length);
            }
            int cdStart = (int)fs.Position;
            for (int i = 0; i < es.Count; i++)
            {
                RawEntry e = es[i];
                byte[] nm = Encoding.UTF8.GetBytes(e.Name);
                int fl = (e.Flags & ~8) | 0x800;
                WU32(fs, 0x02014B50); WU16(fs, 20); WU16(fs, 20); WU16(fs, fl); WU16(fs, e.Method); WU16(fs, e.Time); WU16(fs, e.Date);
                WU32(fs, e.Crc); WU32(fs, (uint)e.Data.Length); WU32(fs, (uint)e.USize); WU16(fs, nm.Length);
                WU16(fs, 0); WU16(fs, 0); WU16(fs, 0); WU16(fs, 0); WU32(fs, 0); WU32(fs, (uint)offs[i]);
                fs.Write(nm, 0, nm.Length);
            }
            int cdLen = (int)fs.Position - cdStart;
            WU32(fs, 0x06054B50); WU16(fs, 0); WU16(fs, 0); WU16(fs, es.Count); WU16(fs, es.Count); WU32(fs, (uint)cdLen); WU32(fs, (uint)cdStart); WU16(fs, 0);
        }
        System.IO.File.Copy(tmp, path, true);
        System.IO.File.Delete(tmp);
        return "";
    }
    // 把指定的 xlsx 內部檔案換成新內容 (其餘原封不動),寫完直接覆蓋原檔
    public static void PatchParts(string path, Dictionary<string, byte[]> parts)
    {
        List<RawEntry> es = ReadRaw(ReadAllShared(path));
        foreach (RawEntry t in es)
        {
            byte[] nd;
            if (!parts.TryGetValue(t.Name, out nd)) continue;
            using (System.IO.MemoryStream o = new System.IO.MemoryStream())
            {
                using (System.IO.Compression.DeflateStream df = new System.IO.Compression.DeflateStream(o, System.IO.Compression.CompressionMode.Compress, true))
                    df.Write(nd, 0, nd.Length);
                t.Data = o.ToArray();
            }
            t.Method = 8; t.Crc = Crc32(nd); t.USize = nd.Length;
        }
        string tmp = path + ".tmp";
        using (System.IO.FileStream fs = new System.IO.FileStream(tmp, System.IO.FileMode.Create))
        {
            List<int> offs = new List<int>();
            foreach (RawEntry e in es)
            {
                offs.Add((int)fs.Position);
                byte[] nm = Encoding.UTF8.GetBytes(e.Name);
                int fl = (e.Flags & ~8) | 0x800;
                WU32(fs, 0x04034B50); WU16(fs, 20); WU16(fs, fl); WU16(fs, e.Method); WU16(fs, e.Time); WU16(fs, e.Date);
                WU32(fs, e.Crc); WU32(fs, (uint)e.Data.Length); WU32(fs, (uint)e.USize); WU16(fs, nm.Length); WU16(fs, 0);
                fs.Write(nm, 0, nm.Length); fs.Write(e.Data, 0, e.Data.Length);
            }
            int cdStart = (int)fs.Position;
            for (int i = 0; i < es.Count; i++)
            {
                RawEntry e = es[i];
                byte[] nm = Encoding.UTF8.GetBytes(e.Name);
                int fl = (e.Flags & ~8) | 0x800;
                WU32(fs, 0x02014B50); WU16(fs, 20); WU16(fs, 20); WU16(fs, fl); WU16(fs, e.Method); WU16(fs, e.Time); WU16(fs, e.Date);
                WU32(fs, e.Crc); WU32(fs, (uint)e.Data.Length); WU32(fs, (uint)e.USize); WU16(fs, nm.Length);
                WU16(fs, 0); WU16(fs, 0); WU16(fs, 0); WU16(fs, 0); WU32(fs, 0); WU32(fs, (uint)offs[i]);
                fs.Write(nm, 0, nm.Length);
            }
            int cdLen = (int)fs.Position - cdStart;
            WU32(fs, 0x06054B50); WU16(fs, 0); WU16(fs, 0); WU16(fs, es.Count); WU16(fs, es.Count); WU32(fs, (uint)cdLen); WU32(fs, (uint)cdStart); WU16(fs, 0);
        }
        System.IO.File.Copy(tmp, path, true);
        System.IO.File.Delete(tmp);
    }
    static void WU16(System.IO.Stream s, int v) { s.WriteByte((byte)(v & 0xFF)); s.WriteByte((byte)((v >> 8) & 0xFF)); }
    static void WU32(System.IO.Stream s, uint v) { WU16(s, (int)(v & 0xFFFF)); WU16(s, (int)(v >> 16)); }

    // LDS 分頁:A 欄 Component、D 欄 Gas_Category、J 欄 TPOC;右半邊 (Mainframe) 的 Component、壓力 Max/Min/Unit、流量 Peak/Min/Unit
    static void ReadLds(Dictionary<string, byte[]> z, List<string> ss, SgForm f)
    {
        Dictionary<long, string> ld = ReadSheet(z, ss, "LDS");
        if (ld == null) return;
        int cComp = 0, cMain = 0, cFloor = 0, cGas = 0, cTpoc = 0, cSize = 0, cPmax = 0, cFpk = 0;
        for (int c = 1; c <= 40; c++)
        {
            string h = N(Get(ld, 2, c));
            if (h == "component") { if (cComp == 0) cComp = c; else if (cMain == 0) cMain = c; }
            else if (h == "floor" && cFloor == 0) cFloor = c;
            else if (h == "gascategory" && cGas == 0) cGas = c;
            else if (h == "tpocnumber" && cTpoc == 0) cTpoc = c;
            else if (h == "connectionsizeod" && cSize == 0) cSize = c;
            else if (h == "pressuremax") cPmax = c;
            else if (h == "flowpeak") cFpk = c;
        }
        if (cGas == 0) return;
        int blank = 0;
        for (int r = 3; r <= 400 && blank < 5; r++)
        {
            string gas = Get(ld, r, cGas), tp = cTpoc > 0 ? Get(ld, r, cTpoc) : "";
            if (gas.Length == 0 && tp.Length == 0) { blank++; continue; }
            blank = 0;
            FormRow w = new FormRow();
            w.Row = r; w.Gas = gas; w.Tpoc = tp;
            w.Component = cMain > 0 && Get(ld, r, cMain).Length > 0 ? Get(ld, r, cMain) : (cComp > 0 ? Get(ld, r, cComp) : "");
            w.Floor = cFloor > 0 ? Get(ld, r, cFloor) : "";
            w.Size = cSize > 0 ? Get(ld, r, cSize) : "";
            string t = tp;
            if (f.Tool.Length > 0 && t.StartsWith(f.Tool + "-", StringComparison.OrdinalIgnoreCase)) t = t.Substring(f.Tool.Length + 1);
            else if (t.IndexOf('-') > 0 && Regex.IsMatch(t, @"^[A-Za-z0-9]+-[A-Za-z]{2}\d+-")) t = t.Substring(t.IndexOf('-') + 1);
            w.TpocShort = t;
            if (cPmax > 0)
            {
                double p1 = Num(Get(ld, r, cPmax)), p2 = Num(Get(ld, r, cPmax + 1)); string pu = Get(ld, r, cPmax + 2);
                double a1 = double.IsNaN(p1) ? double.NaN : PressureKg(p1, pu), a2 = double.IsNaN(p2) ? double.NaN : PressureKg(p2, pu);
                double pv = double.IsNaN(a1) ? a2 : (double.IsNaN(a2) ? a1 : Math.Max(a1, a2));
                if (!double.IsNaN(pv)) { w.P = Math.Round(pv, 2); w.Pressure = Fmt(w.P); }
            }
            if (cFpk > 0)
            {
                double f1 = Num(Get(ld, r, cFpk)), f2 = Num(Get(ld, r, cFpk + 1)); string fu = Get(ld, r, cFpk + 2);
                double b1 = double.IsNaN(f1) ? double.NaN : FlowLpm(f1, fu), b2 = double.IsNaN(f2) ? double.NaN : FlowLpm(f2, fu);
                double fv = double.IsNaN(b1) ? b2 : (double.IsNaN(b2) ? b1 : Math.Max(b1, b2));
                if (!double.IsNaN(fv)) { w.F = Math.Round(fv, 2); w.Flow = Fmt(w.F); }
            }
            f.Lds.Add(w);
        }
    }

    public static SgForm Load(string path)
    {
        Dictionary<string, byte[]> z = ReadZip(path);
        if (!z.ContainsKey("xl/workbook.xml")) throw new Exception("不是有效的 xlsx 檔。");
        List<string> ss = new List<string>();
        if (z.ContainsKey("xl/sharedStrings.xml"))
            foreach (System.Xml.XmlNode si in Xml(z["xl/sharedStrings.xml"]).GetElementsByTagName("si"))
            {
                StringBuilder sb = new StringBuilder();
                foreach (System.Xml.XmlNode ch in si.ChildNodes)
                {
                    if (ch.LocalName == "t") sb.Append(ch.InnerText);
                    else if (ch.LocalName == "r") foreach (System.Xml.XmlNode t in ch.ChildNodes) if (t.LocalName == "t") sb.Append(t.InnerText);
                }
                ss.Add(sb.ToString());
            }
        SgForm f = new SgForm();
        f.FileName = System.IO.Path.GetFileName(path);
        f.Path = path;
        Dictionary<long, string> sg = ReadSheet(z, ss, "SG");
        if (sg == null) throw new Exception("表單裡找不到「SG」分頁。");
        Dictionary<long, string> comp = ReadSheet(z, ss, "Component");
        try
        {
            Dictionary<long, string> frm = ReadSheet(z, ss, "\u5716\u6846");          // 圖框:A 欄標籤、B 欄內容
            if (frm != null)
                for (int r = 1; r <= 40; r++)
                {
                    string lb = N(Get(frm, r, 1)), v = Get(frm, r, 2).Trim();
                    if (lb.Length > 0 && v.Length > 0 && !f.Info.ContainsKey(lb)) f.Info[lb] = v;
                }
            if (comp != null)                                                           // Component 頁最上面幾列:標籤、內容交錯
                for (int r = 1; r <= 3; r++)
                    for (int c = 1; c <= 12; c++)
                    {
                        string lb = N(Get(comp, r, c)), v = Get(comp, r, c + 1).Trim();
                        if (lb.Length > 0 && v.Length > 0 && !f.Info.ContainsKey(lb)) f.Info[lb] = v;
                    }
        }
        catch (Exception) { }
        if (comp != null)
            for (int r = 1; r <= 4 && f.Tool.Length == 0; r++)
                for (int c = 1; c <= 20; c++)
                    if (N(Get(comp, r, c)) == "eqname") { f.Tool = Get(comp, r, c + 1); break; }

        int cGas = 0, cComp = 0, cUnit = 0, cTpoc = 0, cP = 0, cF = 0, cSize = 0, cTake = 0, cFloor = 0;
        for (int r = 1; r <= 2; r++)
            for (int c = 1; c <= 60; c++)
            {
                string h = N(Get(sg, r, c));
                if (h == "gascategory") cGas = c;
                else if (h == "component") cComp = c;
                else if (h == "unitcode") cUnit = c;
                else if (h.Contains("tpocnumber")) cTpoc = c;
                else if (h == "pressure") cP = c;
                else if (h == "flow") cF = c;
                else if (h == "sizeod") cSize = c;
                else if (h == "takeoffno") cTake = c;
                else if (h == "floor" && cFloor == 0) cFloor = c;
            }
        if (cGas == 0) throw new Exception("SG 分頁找不到 Gas_Category 欄。");
        if (cTake == 0) throw new Exception("SG 分頁找不到 Take_Off_No 欄。");
        f.TakeCol = cTake;
        int blank = 0;
        for (int r = 3; r <= 400 && blank < 5; r++)
        {
            string gas = Get(sg, r, cGas), tp = cTpoc > 0 ? Get(sg, r, cTpoc) : "";
            if (gas.Length == 0 && tp.Length == 0) { blank++; continue; }
            blank = 0;
            FormRow w = new FormRow();
            w.Row = r; w.Gas = gas; w.Tpoc = tp; w.TakeOff = Get(sg, r, cTake);
            w.Component = cComp > 0 ? Get(sg, r, cComp) : "";
            w.Unit = cUnit > 0 ? Get(sg, r, cUnit) : "";
            w.Size = cSize > 0 ? Get(sg, r, cSize) : "";
            w.Floor = cFloor > 0 ? Get(sg, r, cFloor) : "";
            string t = tp;
            if (f.Tool.Length > 0 && t.StartsWith(f.Tool + "-", StringComparison.OrdinalIgnoreCase)) t = t.Substring(f.Tool.Length + 1);
            else if (t.IndexOf('-') > 0 && Regex.IsMatch(t, @"^[A-Za-z0-9]+-[A-Za-z]{2}\d+-")) t = t.Substring(t.IndexOf('-') + 1);
            w.TpocShort = t;
            if (cP > 0)
            {
                // Pressure 的 Max、Min 挑數字大的,換算成 kg/cm2
                double p1 = Num(Get(sg, r, cP)), p2 = Num(Get(sg, r, cP + 1)); string pu = Get(sg, r, cP + 2);
                double pk1 = double.IsNaN(p1) ? double.NaN : PressureKg(p1, pu), pk2 = double.IsNaN(p2) ? double.NaN : PressureKg(p2, pu);
                double pv = double.IsNaN(pk1) ? pk2 : (double.IsNaN(pk2) ? pk1 : Math.Max(pk1, pk2));
                if (!double.IsNaN(pv)) { w.P = Math.Round(pv, 2); w.Pressure = Fmt(w.P); }
            }
            if (cF > 0)
            {
                // Flow 的 Peak、Min 挑數字大的,換算成 LPM
                double f1 = Num(Get(sg, r, cF)), f2 = Num(Get(sg, r, cF + 1)); string fu = Get(sg, r, cF + 2);
                double fl1 = double.IsNaN(f1) ? double.NaN : FlowLpm(f1, fu), fl2 = double.IsNaN(f2) ? double.NaN : FlowLpm(f2, fu);
                double fv = double.IsNaN(fl1) ? fl2 : (double.IsNaN(fl2) ? fl1 : Math.Max(fl1, fl2));
                if (!double.IsNaN(fv)) { w.F = Math.Round(fv, 2); w.Flow = Fmt(w.F); }
            }
            f.Rows.Add(w);
        }
        if (f.Rows.Count == 0) throw new Exception("SG 分頁沒有資料列 (從第 3 列開始)。");
        try { ReadLds(z, ss, f); } catch (Exception) { }
        return f;
    }
}

// ===== Book (TAKE OFF BOOK) xlsx 讀取:只讀點位清單,不需要開 Excel =====
class BookRow
{
    public int Row;
    public string Tool = "", Gas = "", Code = "", Stick = "", Chamber = "", Pressure = "", Flow = "", Supply = "", Area = "", Micap = "", Pos = "", Odd = "", Dept = "", Sched = "", SupDate = "";
    public string Combined { get { return Stick.Length > 0 ? Code + "-" + Stick : Code; } }
}

class BookFile
{
    public string FileName = "", Sheet = "", Path = "";
    public List<BookRow> Rows = new List<BookRow>();

    static List<string> SheetNames(Dictionary<string, byte[]> z)
    {
        List<string> l = new List<string>();
        foreach (System.Xml.XmlNode n in SgForm.Xml(z["xl/workbook.xml"]).GetElementsByTagName("sheet"))
            l.Add(((System.Xml.XmlElement)n).GetAttribute("name"));
        return l;
    }

    public static bool LooksLikeForm(string path)
    {
        Dictionary<string, byte[]> z = SgForm.ReadZip(path);
        if (!z.ContainsKey("xl/workbook.xml")) return false;
        bool sg = false, bg = false;
        foreach (string n in SheetNames(z)) { string k = SgForm.N(n); if (k == "sg") sg = true; if (k == "bg") bg = true; }
        return sg && bg;
    }

    [ThreadStatic] static string[] hAreaH;
    [ThreadStatic] static int cAreaCol;
    [ThreadStatic] static int[] cX;   // Micap, 柱位, ODD, DEPT, 承商排點日期
    static string[] Hdr(params string[] names)
    {
        string[] r = new string[names.Length];
        for (int i = 0; i < names.Length; i++) r[i] = SheetData.Norm(names[i]);
        return r;
    }
    static int Pick(Dictionary<int, string> row, string[] names)
    {
        foreach (KeyValuePair<int, string> kv in row)
            foreach (string n in names) if (SheetData.Norm(kv.Value) == n) return kv.Key;
        return 0;
    }

    public static BookFile Load(string path)
    {
        Dictionary<string, byte[]> z = SgForm.ReadZip(path);
        if (!z.ContainsKey("xl/workbook.xml")) throw new Exception("不是有效的 xlsx 檔。");
        List<string> ss = new List<string>();
        if (z.ContainsKey("xl/sharedStrings.xml"))
            using (System.Xml.XmlReader xr = System.Xml.XmlReader.Create(new System.IO.MemoryStream(z["xl/sharedStrings.xml"])))
            {
                StringBuilder sb = null;
                bool adv = false;
                while (adv || xr.Read())
                {
                    adv = false;
                    if (xr.NodeType == System.Xml.XmlNodeType.Element && xr.LocalName == "si")
                    {
                        if (xr.IsEmptyElement) ss.Add(""); else sb = new StringBuilder();
                    }
                    else if (xr.NodeType == System.Xml.XmlNodeType.Element && xr.LocalName == "rPh") { xr.Skip(); adv = true; }
                    else if (xr.NodeType == System.Xml.XmlNodeType.Element && xr.LocalName == "t" && sb != null)
                    {
                        if (!xr.IsEmptyElement) { sb.Append(xr.ReadElementContentAsString()); adv = true; }
                    }
                    else if (xr.NodeType == System.Xml.XmlNodeType.EndElement && xr.LocalName == "si" && sb != null) { ss.Add(sb.ToString()); sb = null; }
                }
            }
        string[] hCode = Hdr("VMB Code", "Take off or VMB", "[VMB][Submain]Code"), hTool = Hdr("Source /Tool Code", "EQ Name", "Tool Code");
        string[] hGas = Hdr("GAS Name"), hStick = Hdr("VMBStick", "Stick"), hCh = Hdr("Tool Chamber"), hP = Hdr("Tool Pressure(kg/cm2)", "Tool Pressure"), hF = Hdr("Tool Max Flow (LPM)", "Tool Max Flow"), hSup = Hdr("Supply Status");
        hAreaH = Hdr("VMB Area");

        foreach (string sheet in SheetNames(z))
        {
            string sp;
            try { sp = SgForm.SheetPathOf(z, sheet); } catch (Exception) { continue; }
            if (!z.ContainsKey(sp)) continue;
            BookFile bf = new BookFile(); bf.FileName = System.IO.Path.GetFileName(path); bf.Path = path; bf.Sheet = sheet; cAreaCol = 0;
            int cCode = 0, cTool = 0, cGas = 0, cStick = 0, cCh = 0, cP = 0, cF = 0, cSup = 0, headerRow = 0, curRow = -1;
            Dictionary<int, string> cur = new Dictionary<int, string>();
            bool found = false;
            using (System.Xml.XmlReader xr = System.Xml.XmlReader.Create(new System.IO.MemoryStream(z[sp])))
            {
                bool more = xr.Read();
                while (more)
                {
                    if (xr.NodeType == System.Xml.XmlNodeType.Element && xr.LocalName == "c")
                    {
                        string r = xr.GetAttribute("r") ?? "", t = xr.GetAttribute("t") ?? "";
                        int i = 0; while (i < r.Length && char.IsLetter(r[i])) i++;
                        int col = SgForm.ColNum(r.Substring(0, i)), rowNo;
                        int.TryParse(r.Substring(i), out rowNo);
                        string v = null;
                        if (!xr.IsEmptyElement)
                        {
                            using (System.Xml.XmlReader sub = xr.ReadSubtree())
                            {
                                bool adv = false;
                                sub.Read();
                                while (adv || sub.Read())
                                {
                                    adv = false;
                                    if (sub.NodeType == System.Xml.XmlNodeType.Element && (sub.LocalName == "v" || sub.LocalName == "t"))
                                    { v = (v ?? "") + sub.ReadElementContentAsString(); adv = true; }
                                }
                            }
                        }
                        more = xr.Read();
                        if (v != null && t == "s") { int si; v = int.TryParse(v, out si) && si >= 0 && si < ss.Count ? ss[si] : ""; }
                        if (rowNo != curRow)
                        {
                            Flush(bf, cur, curRow, ref found, ref headerRow, ref cCode, ref cTool, ref cGas, ref cStick, ref cCh, ref cP, ref cF, ref cSup, hCode, hTool, hGas, hStick, hCh, hP, hF, hSup);
                            cur = new Dictionary<int, string>(); curRow = rowNo;
                            if (!found && rowNo > 60) break;
                        }
                        if (v != null) { v = v.Trim(); if (v.Length > 0) cur[col] = v; }
                    }
                    else more = xr.Read();
                }
            }
            Flush(bf, cur, curRow, ref found, ref headerRow, ref cCode, ref cTool, ref cGas, ref cStick, ref cCh, ref cP, ref cF, ref cSup, hCode, hTool, hGas, hStick, hCh, hP, hF, hSup);
            if (found) return bf;
        }
        throw new Exception("Book 裡找不到點位清單 (需要有 VMB Code、Source /Tool Code、GAS Name 這幾個標題)。");
    }

    static void Flush(BookFile bf, Dictionary<int, string> row, int rowNo, ref bool found, ref int headerRow, ref int cCode, ref int cTool, ref int cGas, ref int cStick, ref int cCh, ref int cP, ref int cF, ref int cSup,
        string[] hCode, string[] hTool, string[] hGas, string[] hStick, string[] hCh, string[] hP, string[] hF, string[] hSup)
    {
        if (rowNo < 0 || row.Count == 0) return;
        if (!found)
        {
            int a = Pick(row, hCode), b = Pick(row, hTool), c = Pick(row, hGas);
            if (a > 0 && b > 0 && c > 0)
            {
                found = true; headerRow = rowNo; cCode = a; cTool = b; cGas = c;
                cStick = Pick(row, hStick); cCh = Pick(row, hCh); cP = Pick(row, hP); cF = Pick(row, hF); cSup = Pick(row, hSup);
                cAreaCol = Pick(row, hAreaH);
                cX = new int[] { Pick(row, Hdr("CLOM", "Micap_id", "MICAP ID", "MICAP NO.", "Micap No")), Pick(row, Hdr("機台柱位", "柱位")), Pick(row, Hdr("ODD Date", "ODD")), Pick(row, Hdr("DEPT")), Pick(row, Hdr("承商排點日期")), Pick(row, Hdr("Supply Date")) };
            }
            return;
        }
        string code; row.TryGetValue(cCode, out code);
        if (string.IsNullOrEmpty(code)) return;
        BookRow br = new BookRow();
        br.Row = rowNo; br.Code = code;
        string v;
        if (row.TryGetValue(cTool, out v)) br.Tool = v;
        if (row.TryGetValue(cGas, out v)) br.Gas = v;
        if (cStick > 0 && row.TryGetValue(cStick, out v)) br.Stick = v;
        if (cCh > 0 && row.TryGetValue(cCh, out v)) br.Chamber = v;
        if (cP > 0 && row.TryGetValue(cP, out v)) br.Pressure = v;
        if (cF > 0 && row.TryGetValue(cF, out v)) br.Flow = v;
        if (cSup > 0 && row.TryGetValue(cSup, out v)) br.Supply = v;
        if (cAreaCol > 0 && row.TryGetValue(cAreaCol, out v)) br.Area = v;
        if (cX != null)
        {
            if (cX[0] > 0 && row.TryGetValue(cX[0], out v)) br.Micap = v;
            if (cX[1] > 0 && row.TryGetValue(cX[1], out v)) br.Pos = v;
            if (cX[2] > 0 && row.TryGetValue(cX[2], out v)) br.Odd = v;
            if (cX[3] > 0 && row.TryGetValue(cX[3], out v)) br.Dept = v;
            if (cX[4] > 0 && row.TryGetValue(cX[4], out v)) br.Sched = v;
            if (cX[5] > 0 && row.TryGetValue(cX[5], out v)) br.SupDate = v;
        }
        bf.Rows.Add(br);
    }
}

// ===== 使用率 xlsx (A1A2 / A3 / A3-2):依 Book 填「變更說明」新增一列,並在各分頁「已使用」欄加上 port 數 =====
class UsageEdit
{
    public string Sheet = "", Cell = "", Label = "";
    public int Row, Col;
    public string Kind = "text";        // text 文字、date 日期、add 在原有數字上加 Add
    public string Text = "";
    public double Num;
    public int Add;
    public string Old = "", New = "";
}

class UsageFile
{
    public string Path = "", FileName = "", Family = "", LogSheet = "";
    Dictionary<string, byte[]> z;
    List<string> ss = new List<string>();
    List<string> sheetNames = new List<string>();
    Dictionary<string, System.Xml.XmlDocument> docs = new Dictionary<string, System.Xml.XmlDocument>(StringComparer.OrdinalIgnoreCase);
    Dictionary<string, byte[]> origParts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
    List<bool> dateXf = new List<bool>();
    // 變更說明的欄位 (欄號)
    int cDate, cTool, cGas, cLoc, cDesc;

    public static bool LooksLikeUsage(string path)
    {
        Dictionary<string, byte[]> zz = SgForm.ReadZip(path);
        if (!zz.ContainsKey("xl/workbook.xml")) return false;
        foreach (System.Xml.XmlNode n in SgForm.Xml(zz["xl/workbook.xml"]).GetElementsByTagName("sheet"))
            {
                string k = ((System.Xml.XmlElement)n).GetAttribute("name").Replace(" ", "");
                if (k == "使用率變更說明" || k == "使用率(A3)變更說明" || k == "變更說明(A3-2)") return true;     // Book 也有一頁叫「變更說明」,所以要完全相同才算
            }
        return false;
    }

    public static UsageFile Load(string path)
    {
        UsageFile u = new UsageFile();
        u.Path = path; u.FileName = System.IO.Path.GetFileName(path);
        u.z = SgForm.ReadZip(path);
        if (!u.z.ContainsKey("xl/workbook.xml")) throw new Exception("不是有效的 xlsx 檔。");
        foreach (System.Xml.XmlNode n in SgForm.Xml(u.z["xl/workbook.xml"]).GetElementsByTagName("sheet"))
            u.sheetNames.Add(((System.Xml.XmlElement)n).GetAttribute("name"));
        foreach (string n in u.sheetNames)
        {
            string k = n.Replace(" ", "");
            if (k == "使用率變更說明") { u.Family = "A1A2"; u.LogSheet = n; }
            else if (k == "使用率(A3)變更說明") { u.Family = "A3"; u.LogSheet = n; }
            else if (k == "變更說明(A3-2)") { u.Family = "A3-2"; u.LogSheet = n; }
        }
        if (u.Family.Length == 0) throw new Exception("這不是使用率檔 (找不到「使用率變更說明」「使用率(A3)變更說明」「變更說明(A3-2)」分頁)。");
        if (u.Family == "A1A2") { u.cDate = 2; u.cTool = 3; u.cGas = 5; u.cLoc = 6; u.cDesc = 7; }
        else { u.cDate = 1; u.cTool = 2; u.cGas = 4; u.cLoc = 5; u.cDesc = 6; }
        if (u.z.ContainsKey("xl/sharedStrings.xml"))
            foreach (System.Xml.XmlNode si in SgForm.Xml(u.z["xl/sharedStrings.xml"]).GetElementsByTagName("si"))
            {
                StringBuilder sb = new StringBuilder();
                foreach (System.Xml.XmlNode t in si.ChildNodes)
                {
                    if (t.LocalName == "t") sb.Append(t.InnerText);
                    else if (t.LocalName == "r") foreach (System.Xml.XmlNode tt in t.ChildNodes) if (tt.LocalName == "t") sb.Append(tt.InnerText);
                }
                u.ss.Add(sb.ToString());
            }
        u.ReadStyles();
        return u;
    }

    void ReadStyles()
    {
        if (!z.ContainsKey("xl/styles.xml")) return;
        System.Xml.XmlDocument d = SgForm.Xml(z["xl/styles.xml"]);
        Dictionary<int, string> custom = new Dictionary<int, string>();
        foreach (System.Xml.XmlNode n in d.GetElementsByTagName("numFmt"))
        {
            int id; System.Xml.XmlElement e = (System.Xml.XmlElement)n;
            if (int.TryParse(e.GetAttribute("numFmtId"), out id)) custom[id] = e.GetAttribute("formatCode");
        }
        foreach (System.Xml.XmlNode cx in d.GetElementsByTagName("cellXfs"))
            foreach (System.Xml.XmlNode xf in cx.ChildNodes)
            {
                System.Xml.XmlElement e = xf as System.Xml.XmlElement;
                if (e == null || e.LocalName != "xf") continue;
                int id; int.TryParse(e.GetAttribute("numFmtId"), out id);
                bool isDate = (id >= 14 && id <= 22) || (id >= 45 && id <= 47);
                string code;
                if (custom.TryGetValue(id, out code))
                {
                    string c = Regex.Replace(Regex.Replace(code, "\"[^\"]*\"", ""), @"\[[^\]]*\]", "").ToLowerInvariant();
                    isDate = c.IndexOf('y') >= 0 || c.IndexOf('d') >= 0;
                }
                dateXf.Add(isDate);
            }
    }

    // ---- 工作表 XML ----
    System.Xml.XmlDocument Doc(string sheet)
    {
        System.Xml.XmlDocument d;
        if (docs.TryGetValue(sheet, out d)) return d;
        string sp = SgForm.SheetPathOf(z, sheet);
        if (!z.ContainsKey(sp)) throw new Exception("找不到分頁「" + sheet + "」。");
        d = SgForm.Xml(z[sp]);
        docs[sheet] = d; origParts[sheet] = null;
        return d;
    }

    static System.Xml.XmlNode SheetDataNode(System.Xml.XmlDocument d)
    {
        foreach (System.Xml.XmlNode n in d.GetElementsByTagName("sheetData")) return n;
        throw new Exception("工作表格式不符。");
    }

    static int RowOf(System.Xml.XmlElement r) { int n; int.TryParse(r.GetAttribute("r"), out n); return n; }
    static int ColOfRef(string r) { int i = 0; while (i < r.Length && char.IsLetter(r[i])) i++; return SgForm.ColNum(r.Substring(0, i)); }

    static string ColLetters(int n)
    {
        string s = "";
        while (n > 0) { int m = (n - 1) % 26; s = (char)('A' + m) + s; n = (n - 1) / 26; }
        return s;
    }

    System.Xml.XmlElement FindRow(System.Xml.XmlDocument d, int row)
    {
        foreach (System.Xml.XmlNode n in SheetDataNode(d).ChildNodes)
        {
            System.Xml.XmlElement e = n as System.Xml.XmlElement;
            if (e != null && e.LocalName == "row") { int r = RowOf(e); if (r == row) return e; if (r > row) return null; }
        }
        return null;
    }

    System.Xml.XmlElement GetCell(System.Xml.XmlDocument d, int row, int col, bool create)
    {
        System.Xml.XmlElement re = FindRow(d, row);
        string ns = d.DocumentElement.NamespaceURI;
        if (re == null)
        {
            if (!create) return null;
            re = d.CreateElement("row", ns); re.SetAttribute("r", row.ToString());
            System.Xml.XmlNode before = null;
            foreach (System.Xml.XmlNode n in SheetDataNode(d).ChildNodes)
            { System.Xml.XmlElement e = n as System.Xml.XmlElement; if (e != null && e.LocalName == "row" && RowOf(e) > row) { before = n; break; } }
            if (before != null) SheetDataNode(d).InsertBefore(re, before); else SheetDataNode(d).AppendChild(re);
        }
        System.Xml.XmlNode bf = null;
        foreach (System.Xml.XmlNode n in re.ChildNodes)
        {
            System.Xml.XmlElement ce = n as System.Xml.XmlElement;
            if (ce == null || ce.LocalName != "c") continue;
            int cc = ColOfRef(ce.GetAttribute("r"));
            if (cc == col) return ce;
            if (cc > col && bf == null) bf = n;
        }
        if (!create) return null;
        System.Xml.XmlElement c = d.CreateElement("c", ns); c.SetAttribute("r", ColLetters(col) + row);
        if (bf != null) re.InsertBefore(c, bf); else re.AppendChild(c);
        return c;
    }

    string Text(System.Xml.XmlElement c)
    {
        if (c == null) return "";
        string t = c.GetAttribute("t");
        if (t == "inlineStr")
        {
            StringBuilder sb = new StringBuilder();
            foreach (System.Xml.XmlNode is1 in c.ChildNodes) if (is1.LocalName == "is") foreach (System.Xml.XmlNode x in is1.ChildNodes)
                    { if (x.LocalName == "t") sb.Append(x.InnerText); else if (x.LocalName == "r") foreach (System.Xml.XmlNode y in x.ChildNodes) if (y.LocalName == "t") sb.Append(y.InnerText); }
            return sb.ToString();
        }
        string v = "";
        foreach (System.Xml.XmlNode x in c.ChildNodes) if (x.LocalName == "v") v = x.InnerText;
        if (t == "s") { int i; return int.TryParse(v, out i) && i >= 0 && i < ss.Count ? ss[i] : ""; }
        return v;
    }

    static System.Xml.XmlElement Child(System.Xml.XmlElement c, string name)
    { foreach (System.Xml.XmlNode x in c.ChildNodes) if (x.LocalName == name) return (System.Xml.XmlElement)x; return null; }

    void Clear(System.Xml.XmlElement c)
    { while (c.HasChildNodes) c.RemoveChild(c.FirstChild); if (c.HasAttribute("t")) c.RemoveAttribute("t"); }

    void SetText(System.Xml.XmlDocument d, System.Xml.XmlElement c, string text)
    {
        Clear(c); string ns = d.DocumentElement.NamespaceURI;
        c.SetAttribute("t", "inlineStr");
        System.Xml.XmlElement is1 = d.CreateElement("is", ns), t = d.CreateElement("t", ns);
        t.SetAttribute("space", "http://www.w3.org/XML/1998/namespace", "preserve");
        t.InnerText = text; is1.AppendChild(t); c.AppendChild(is1);
    }

    void SetNum(System.Xml.XmlDocument d, System.Xml.XmlElement c, double v)
    {
        Clear(c);
        System.Xml.XmlElement ve = d.CreateElement("v", d.DocumentElement.NamespaceURI);
        ve.InnerText = v.ToString("0.###############", CultureInfo.InvariantCulture); c.AppendChild(ve);
    }

    bool IsDateCell(System.Xml.XmlElement c)
    {
        int s; return int.TryParse(c.GetAttribute("s"), out s) && s >= 0 && s < dateXf.Count && dateXf[s];
    }

    // 新儲存格沿用上一列同欄的格式
    void CopyStyle(System.Xml.XmlDocument d, System.Xml.XmlElement c, int refRow, int col)
    {
        if (c.HasAttribute("s") && c.GetAttribute("s") != "0") return;
        System.Xml.XmlElement r = GetCell(d, refRow, col, false);
        if (r != null && r.HasAttribute("s")) c.SetAttribute("s", r.GetAttribute("s"));
    }

    static double Serial(DateTime dt) { return (dt.Date - new DateTime(1899, 12, 30)).TotalDays; }

    static DateTime? ParseDateCell(string v)
    {
        double d; v = (v ?? "").Trim();
        if (v.Length == 0) return null;
        if (double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out d) && d > 20000 && d < 80000) return new DateTime(1899, 12, 30).AddDays(d);
        Match m = Regex.Match(v, @"(\d{4})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*(\d{1,2})");
        if (m.Success) { try { return new DateTime(int.Parse(m.Groups[1].Value), int.Parse(m.Groups[2].Value), int.Parse(m.Groups[3].Value)); } catch (Exception) { } }
        return null;
    }

    // ---- 分頁/區域/Location 的對應 ----
    // Book 的 VMB Area → (使用率分頁, 分頁裡的「區域」, 變更說明的 Location);不屬於這個檔案或沒有對應分頁時回傳 false
    public bool Classify(string area, out string sheet, out string region, out string loc, out string why)
    {
        sheet = region = loc = ""; why = "";
        string a = Regex.Replace((area ?? "").Trim(), @"\s+", " ");
        Match m;
        if (Family == "A3-2")
        {
            m = Regex.Match(a, @"^A3-2([ab]) (L\d+)-([SN])$", RegexOptions.IgnoreCase);
            if (!m.Success) { why = "區域「" + a + "」不是 A3-2 的區域"; return false; }
            string ab = m.Groups[1].Value.ToLower(), ns = m.Groups[3].Value.ToUpper() == "S" ? "南" : "北";
            sheet = "A3-2" + ab + "(" + ns + ")"; region = "A3-2" + ab + " " + m.Groups[2].Value.ToUpper() + "-" + m.Groups[3].Value.ToUpper();
            loc = "A3-2-" + m.Groups[2].Value.ToUpper();
            return true;
        }
        if (Family == "A3")
        {
            m = Regex.Match(a, @"^A3 (?:FAB |HPM )?(L\d+) P1-([SN])$", RegexOptions.IgnoreCase);
            if (m.Success)
            {
                string fl = m.Groups[1].Value.ToUpper(), sn = m.Groups[2].Value.ToUpper();
                sheet = sn == "S" ? "使用率(A3)9柱以南" : "使用率(A3)9柱以北"; region = "A3-1 " + fl + "-" + sn; loc = "A3-1 " + fl;
                return true;
            }
            m = Regex.Match(a, @"^A3-1 FAB (L\d+)-([SN])$", RegexOptions.IgnoreCase);       // 新的區域寫法:A3-1 FAB L20-N
            if (m.Success)
            {
                string fl = m.Groups[1].Value.ToUpper(), sn = m.Groups[2].Value.ToUpper();
                sheet = sn == "S" ? "使用率(A3)9柱以南" : "使用率(A3)9柱以北"; region = "A3-1 " + fl + "-" + sn; loc = "A3-1 " + fl;
                return true;
            }
            m = Regex.Match(a, @"^A3 HPM (L\d+) P1$", RegexOptions.IgnoreCase);
            if (m.Success) { sheet = "使用率(A3)9柱以南"; region = "A3-1 " + m.Groups[1].Value.ToUpper() + " HPM"; loc = region; return true; }
            m = Regex.Match(a, @"^A3 (L\d+) CC LAB$", RegexOptions.IgnoreCase);
            if (m.Success) { sheet = "使用率(A3)9柱以南"; region = "A3-1 " + m.Groups[1].Value.ToUpper() + " CC LAB"; loc = region; return true; }
            m = Regex.Match(a, @"^A3 (L\d+) P1-EUV$", RegexOptions.IgnoreCase);
            if (m.Success) { loc = "A3-1 " + m.Groups[1].Value.ToUpper() + " EUV"; why = "區域「" + a + "」在使用率檔沒有對應分頁,已只記在變更說明"; return false; }
            why = "區域「" + a + "」不是 A3 的區域"; return false;
        }
        // A1A2
        m = Regex.Match(a, @"^(A[12]) (L\d+) P(\d)$", RegexOptions.IgnoreCase);
        if (m.Success)
        {
            string ar = m.Groups[1].Value.ToUpper();
            sheet = "使用率(" + ar + ")"; region = ar + "-" + m.Groups[3].Value + " " + m.Groups[2].Value.ToUpper(); loc = region; return true;
        }
        m = Regex.Match(a, @"^(A2) (L\d+) (\d+%)$", RegexOptions.IgnoreCase);
        if (m.Success) { sheet = "使用率(A2)"; region = "A2-1 " + m.Groups[2].Value.ToUpper() + "(" + m.Groups[3].Value + ")"; loc = a; return true; }
        m = Regex.Match(a, @"^(A1) (L\d+) (FAB|Cu)$", RegexOptions.IgnoreCase);
        if (m.Success) { sheet = "使用率(A1)"; region = a.ToUpper(); loc = a; return true; }
        why = "區域「" + a + "」不是 A1/A2 的區域"; return false;
    }

    // 特殊混氣 (例:CEG39A(Gas B)) 不寫
    public static bool IsSpecialMix(string gas) { return Regex.IsMatch(gas ?? "", @"\(\s*Gas\s*[A-Z]\s*\)|^\s*Gas\s+[A-Z]\b", RegexOptions.IgnoreCase); }

    // 使用率分頁:標題列找 區域 / 氣體名稱 / 已使用 欄,回傳每一列 (列號, 區域, 氣體)
    class UseSheet { public int UsedCol, RegCol = 2, GasCol = 4; public List<int> Rows = new List<int>(); public List<string> Regions = new List<string>(), Gases = new List<string>(); }
    Dictionary<string, UseSheet> useCache = new Dictionary<string, UseSheet>(StringComparer.OrdinalIgnoreCase);

    UseSheet UseInfo(string sheet)
    {
        UseSheet us;
        if (useCache.TryGetValue(sheet, out us)) return us;
        us = new UseSheet(); useCache[sheet] = us;
        if (!sheetNames.Contains(sheet)) return us;
        System.Xml.XmlDocument d = Doc(sheet);
        int hdrRow = 0;
        foreach (System.Xml.XmlNode n in SheetDataNode(d).ChildNodes)
        {
            System.Xml.XmlElement re = n as System.Xml.XmlElement;
            if (re == null || re.LocalName != "row") continue;
            int rn = RowOf(re);
            if (rn > 6) break;
            foreach (System.Xml.XmlNode cn in re.ChildNodes)
            {
                System.Xml.XmlElement ce = cn as System.Xml.XmlElement;
                if (ce == null) continue;
                string t = Regex.Replace(Text(ce), @"\s+", "");
                int col = ColOfRef(ce.GetAttribute("r"));
                if (t.StartsWith("已使用") && us.UsedCol == 0) { us.UsedCol = col; hdrRow = Math.Max(hdrRow, rn); }
                else if (t == "區域") { us.RegCol = col; hdrRow = Math.Max(hdrRow, rn); }
                else if (t == "氣體名稱") { us.GasCol = col; hdrRow = Math.Max(hdrRow, rn); }
            }
        }
        foreach (System.Xml.XmlNode n in SheetDataNode(d).ChildNodes)
        {
            System.Xml.XmlElement re = n as System.Xml.XmlElement;
            if (re == null || re.LocalName != "row") continue;
            int rn = RowOf(re);
            if (rn <= hdrRow) continue;
            string rg = "", gs = "";
            foreach (System.Xml.XmlNode cn in re.ChildNodes)
            {
                System.Xml.XmlElement ce = cn as System.Xml.XmlElement;
                if (ce == null) continue;
                int col = ColOfRef(ce.GetAttribute("r"));
                if (col == us.RegCol) rg = Text(ce).Trim(); else if (col == us.GasCol) gs = Text(ce).Trim();
            }
            if (rg.Length > 0 && gs.Length > 0) { us.Rows.Add(rn); us.Regions.Add(rg); us.Gases.Add(gs); }
        }
        return us;
    }

    public List<string> RemovedGases = new List<string>();       // 舊紀錄有、但 Book 已沒有的氣體 (取消排點)
    static string Kx(string s) { return Regex.Replace(s ?? "", "[^A-Za-z0-9%]", "").ToUpperInvariant(); }

    // 在分頁裡找 (區域, 氣體) 那一列;找不到或有多個近似時回傳 0 並說明原因
    int FindUseRow(UseSheet us, string region, string gas, out string why)
    {
        why = "";
        List<int> exact = new List<int>(), loose = new List<int>();
        for (int i = 0; i < us.Rows.Count; i++)
        {
            if (!string.Equals(Regex.Replace(us.Regions[i], @"\s+", " "), region, StringComparison.OrdinalIgnoreCase)) continue;
            if (Kx(us.Gases[i]) == Kx(gas)) exact.Add(us.Rows[i]);
            else if (MainForm.GasBaseEqPublic(us.Gases[i], gas)) loose.Add(us.Rows[i]);
        }
        if (exact.Count >= 1) return exact[0];
        if (loose.Count == 1) return loose[0];
        if (loose.Count > 1) { why = "「" + region + "」有 " + loose.Count + " 列近似的氣體名稱,請手動填"; return 0; }
        why = "「" + region + "」找不到氣體 " + gas;
        return 0;
    }

    // ---- 規劃要改的儲存格 ----
    public List<UsageEdit> Plan(string tool, List<BookRow> rows, DateTime date, DateTime? odd, out string gasType, out string location, out List<string> notes, out bool already)
    {
        List<UsageEdit> edits = new List<UsageEdit>();
        notes = new List<string>(); already = false; gasType = ""; location = "";
        System.Xml.XmlDocument ld = Doc(LogSheet);
        // 變更說明:已有這台機台的列就更新那一列 (「已使用」只加上和舊紀錄的差,不會重複累加)
        int lastRow = 0, existRow = 0; string oldGasText = "", oldLocText = "";
        foreach (System.Xml.XmlNode n in SheetDataNode(ld).ChildNodes)
        {
            System.Xml.XmlElement re = n as System.Xml.XmlElement;
            if (re == null || re.LocalName != "row") continue;
            int rn = RowOf(re);
            string t = "", dv = "";
            foreach (System.Xml.XmlNode cn in re.ChildNodes)
            {
                System.Xml.XmlElement ce = cn as System.Xml.XmlElement;
                if (ce == null) continue;
                int col = ColOfRef(ce.GetAttribute("r"));
                if (col == cTool) t = Text(ce).Trim(); else if (col == cDate) dv = Text(ce);
            }
            string dvKeep = dv;
            if (rn >= 2 && t.Length > 0)
            {
                lastRow = Math.Max(lastRow, rn);
                if (string.Equals(Regex.Replace(t, @"\s", ""), tool, StringComparison.OrdinalIgnoreCase))
                {
                    existRow = rn; already = true; oldGasText = ""; oldLocText = "";
                    double ser; Match dm = Regex.Match(dvKeep ?? "", @"(\d{4})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*(\d{1,2})");
                    if (dm.Success) { try { date = new DateTime(int.Parse(dm.Groups[1].Value), int.Parse(dm.Groups[2].Value), int.Parse(dm.Groups[3].Value)); } catch (Exception) { } }
                    else if (double.TryParse((dvKeep ?? "").Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out ser) && ser > 30000 && ser < 80000) date = new DateTime(1899, 12, 30).AddDays(Math.Floor(ser));
                    foreach (System.Xml.XmlNode cn in re.ChildNodes)
                    {
                        System.Xml.XmlElement ce = cn as System.Xml.XmlElement;
                        if (ce == null) continue;
                        int oc = ColOfRef(ce.GetAttribute("r"));
                        if (oc == cGas) oldGasText = Text(ce); else if (oc == cLoc) oldLocText = Text(ce);
                    }
                }
            }
        }
        Dictionary<string, string> oldName = new Dictionary<string, string>();
        Dictionary<string, int> oldLeft = new Dictionary<string, int>();      // 舊紀錄裡每種氣體已經加過幾個 port
        if (existRow > 0)
            foreach (string part in Regex.Split(oldGasText, @"[,\r\n]+"))
            {
                string pt = part.Trim(); if (pt.Length == 0) continue;
                int cnt = 1; Match mm = Regex.Match(pt, @"^(.*?)\s*\*\s*(\d+)$");
                if (mm.Success) { pt = mm.Groups[1].Value.Trim(); cnt = int.Parse(mm.Groups[2].Value); }
                int cur; oldLeft.TryGetValue(Kx(pt), out cur); oldLeft[Kx(pt)] = cur + cnt; oldName[Kx(pt)] = pt;
            }

        // 這台機台在 Book 的點位 (依檔案種類分類)
        Dictionary<string, int> gasCount = new Dictionary<string, int>(); List<string> gasOrder = new List<string>();
        List<string> locs = new List<string>();
        Dictionary<string, int> useCount = new Dictionary<string, int>(); List<string> useOrder = new List<string>();
        Dictionary<string, string[]> useKey = new Dictionary<string, string[]>(); Dictionary<string, string> useLoc = new Dictionary<string, string>();
        List<string> skipped = new List<string>();
        foreach (BookRow r in rows)
        {
            if (!string.Equals(Regex.Replace(r.Tool, @"\s", ""), tool, StringComparison.OrdinalIgnoreCase)) continue;
            if (r.Gas.Length == 0) continue;
            string sheet, region, loc, why;
            bool ok = Classify(r.Area, out sheet, out region, out loc, out why);
            if (!ok && loc.Length == 0) { if (why.Length > 0 && !skipped.Contains(why)) skipped.Add(why); continue; }
            if (!ok && why.Length > 0 && !skipped.Contains(why)) skipped.Add(why);
            if (loc.Length > 0 && !locs.Contains(loc)) locs.Add(loc);
            if (IsSpecialMix(r.Gas)) { string w = "特殊混氣 " + r.Gas + " 不寫"; if (!skipped.Contains(w)) skipped.Add(w); continue; }
            if (!gasCount.ContainsKey(r.Gas)) { gasCount[r.Gas] = 0; gasOrder.Add(r.Gas); }
            gasCount[r.Gas]++;
            if (!ok) continue;
            string key = sheet + "\u0001" + region + "\u0001" + r.Gas;
            if (!useCount.ContainsKey(key)) { useCount[key] = 0; useOrder.Add(key); useKey[key] = new string[] { sheet, region, r.Gas }; useLoc[key] = loc; }
            useCount[key]++;
        }
        notes.AddRange(skipped);
        if (gasOrder.Count == 0) { notes.Add("Book 裡找不到機台 " + tool + " 在這個使用率檔的點位。"); return edits; }
        List<string> gl = new List<string>();
        foreach (string g in gasOrder) gl.Add(gasCount[g] > 1 ? g + "*" + gasCount[g] : g);
        gasType = string.Join(",", gl.ToArray());
        location = string.Join("\n", locs.ToArray());

        // 變更說明新增一列
        int nr = existRow > 0 ? existRow : lastRow + 1;
        if (existRow > 0) notes.Add("「" + LogSheet + "」第 " + existRow + " 列已有 " + tool + ",改成更新那一列;「已使用」只加上和舊紀錄的差,舊紀錄有但 Book 已沒有的氣體會扣掉");
        DateTime o = odd.HasValue ? odd.Value : date;
        string desc = Family == "A1A2" ? "新增機台" : "(預排)(" + o.Year + "/" + o.Month.ToString("00") + "月)新增機台";
        string dfmt = Family == "A1A2" ? "yyyy-MM-dd" : "yyyy/MM/dd";
        Action<int, string, string, string> addText = delegate (int col, string label, string val, string kind)
        {
            UsageEdit e = new UsageEdit(); e.Sheet = LogSheet; e.Row = nr; e.Col = col; e.Cell = ColLetters(col) + nr; e.Label = label; e.Kind = kind; e.Text = val; e.New = val;
            if (kind == "date") { e.Num = Serial(date); e.New = date.ToString(dfmt, CultureInfo.InvariantCulture); }
            edits.Add(e);
        };
        if (existRow == 0) addText(cDate, "Date", "", "date");      // 使用率裡已有的機台:沿用舊的排點日期
        addText(cTool, "Tool Code", tool, "text");
        addText(cGas, "Gas Type", gasType, "text");
        addText(cLoc, "Location", location, "text");
        addText(cDesc, "Description", desc, "text");

        // 各分頁「已使用」加上 port 數
        foreach (string key in useOrder)
        {
            string[] k = useKey[key];
            if (!sheetNames.Contains(k[0])) { notes.Add("使用率檔沒有分頁「" + k[0] + "」(" + k[2] + " ×" + useCount[key] + " 未寫)"); continue; }
            UseSheet us = UseInfo(k[0]);
            if (us.UsedCol == 0) { notes.Add("分頁「" + k[0] + "」找不到「已使用」欄"); continue; }
            string why;
            int row = FindUseRow(us, k[1], k[2], out why);
            if (row == 0) { notes.Add("「" + k[0] + "」" + why + " (×" + useCount[key] + " 未寫)"); continue; }
            System.Xml.XmlDocument d = Doc(k[0]);
            System.Xml.XmlElement c = GetCell(d, row, us.UsedCol, false);
            string old = c == null ? "" : Text(c);
            bool hasF = c != null && Child(c, "f") != null;
            double ov = 0;
            if (!hasF && old.Length > 0 && !double.TryParse(old, NumberStyles.Float, CultureInfo.InvariantCulture, out ov)) { notes.Add("「" + k[0] + "」" + ColLetters(us.UsedCol) + row + " 的內容「" + old + "」不是數字 (未寫)"); continue; }
            int toAdd = useCount[key], left; string gk = Kx(k[2]);
            if (oldLeft.TryGetValue(gk, out left) && left > 0) { int used = Math.Min(left, toAdd); oldLeft[gk] = left - used; toAdd -= used; }
            if (toAdd == 0) continue;
            UsageEdit e = new UsageEdit(); e.Sheet = k[0]; e.Row = row; e.Col = us.UsedCol; e.Cell = ColLetters(us.UsedCol) + row; e.Kind = "add"; e.Add = toAdd;
            e.Label = k[1] + " " + k[2]; e.Old = hasF ? "=公式" : old; e.New = hasF ? "公式" + (toAdd > 0 ? "+" : "") + toAdd : (ov + toAdd).ToString(CultureInfo.InvariantCulture); e.Num = ov + toAdd;
            edits.Add(e);
        }
        // 舊紀錄裡有、但 Book 已經沒有的氣體:把當時加上去的 port 數從「已使用」扣掉
        List<string> oldLocs = new List<string>();
        foreach (string ol in Regex.Split(oldLocText ?? "", @"[\r\n]+")) if (ol.Trim().Length > 0) oldLocs.Add(Regex.Replace(ol.Trim(), @"\s+", " "));
        foreach (KeyValuePair<string, int> kv in new List<KeyValuePair<string, int>>(oldLeft))
        {
            if (kv.Value <= 0) continue;
            string gname = oldName.ContainsKey(kv.Key) ? oldName[kv.Key] : kv.Key;
            RemovedGases.Add(gname);
            Dictionary<string, string[]> cand = new Dictionary<string, string[]>();
            foreach (string key in useOrder) if (oldLocs.Count == 0 || oldLocs.Contains(Regex.Replace(useLoc[key], @"\s+", " "))) cand[useKey[key][0] + "\u0001" + useKey[key][1]] = useKey[key];
            if (cand.Count == 0) foreach (string key in useOrder) cand[useKey[key][0] + "\u0001" + useKey[key][1]] = useKey[key];
            if (cand.Count != 1) { notes.Add("舊紀錄的氣體 " + gname + " (" + kv.Value + " 個 port) 已不在 Book,但無法判斷要從哪個區域扣除,「已使用」沒有扣除,請自行確認"); continue; }
            string[] k = null; foreach (string[] v in cand.Values) k = v;
            if (!sheetNames.Contains(k[0])) { notes.Add("舊紀錄的氣體 " + gname + " 已不在 Book,但使用率檔沒有分頁「" + k[0] + "」,請自行扣除 " + kv.Value + " 個 port"); continue; }
            UseSheet us = UseInfo(k[0]);
            string why2; int row2 = us.UsedCol == 0 ? 0 : FindUseRow(us, k[1], gname, out why2);
            if (row2 == 0) { notes.Add("舊紀錄的氣體 " + gname + " (" + kv.Value + " 個 port) 已不在 Book,但在「" + k[0] + "」找不到「" + k[1] + "」的這個氣體,「已使用」沒有扣除,請自行確認"); continue; }
            System.Xml.XmlDocument d2 = Doc(k[0]);
            System.Xml.XmlElement c2 = GetCell(d2, row2, us.UsedCol, false);
            string old2 = c2 == null ? "" : Text(c2);
            bool hasF2 = c2 != null && Child(c2, "f") != null;
            double ov2 = 0;
            if (!hasF2 && old2.Length > 0 && !double.TryParse(old2, NumberStyles.Float, CultureInfo.InvariantCulture, out ov2)) { notes.Add("「" + k[0] + "」" + ColLetters(us.UsedCol) + row2 + " 的內容「" + old2 + "」不是數字 (舊氣體 " + gname + " 未扣)"); continue; }
            int sub = kv.Value;
            if (!hasF2 && ov2 - sub < 0) { sub = (int)Math.Round(ov2); notes.Add("「" + k[0] + "」" + ColLetters(us.UsedCol) + row2 + " 目前只有 " + ov2 + ",舊氣體 " + gname + " 只能扣到 0"); }
            if (sub == 0 && !hasF2) continue;
            UsageEdit ee = new UsageEdit(); ee.Sheet = k[0]; ee.Row = row2; ee.Col = us.UsedCol; ee.Cell = ColLetters(us.UsedCol) + row2; ee.Kind = "add"; ee.Add = -sub;
            ee.Label = k[1] + " " + gname + " (舊紀錄已不在 Book,扣除)"; ee.Old = hasF2 ? "=公式" : old2; ee.New = hasF2 ? "公式-" + sub : (ov2 - sub).ToString(CultureInfo.InvariantCulture); ee.Num = ov2 - sub;
            edits.Add(ee);
            oldLeft[kv.Key] = 0;
        }
        return edits;
    }

    // ---- 寫檔 (直接改 xlsx,覆蓋原檔) ----
    public void ApplyToXml(List<UsageEdit> edits)
    {
        foreach (UsageEdit e in edits)
        {
            System.Xml.XmlDocument d = Doc(e.Sheet);
            System.Xml.XmlElement c = GetCell(d, e.Row, e.Col, true);
            if (e.Sheet == LogSheet) CopyStyle(d, c, e.Row - 1, e.Col);
            if (e.Kind == "text") SetText(d, c, e.Text);
            else if (e.Kind == "date")
            { if (IsDateCell(c)) SetNum(d, c, e.Num); else SetText(d, c, e.New); }
            else
            {
                System.Xml.XmlElement f = Child(c, "f");
                if (f != null) { f.InnerText = f.InnerText + (e.Add >= 0 ? "+" : "") + e.Add; System.Xml.XmlElement v = Child(c, "v"); if (v != null) c.RemoveChild(v); if (c.HasAttribute("t")) c.RemoveAttribute("t"); }
                else SetNum(d, c, e.Num);
            }
        }
    }

    // ---- 把變更說明裡這台機台的列 (Date ~ Description) 畫成圖片 ----
    class XfStyle { public Color? Fill, FontColor; public bool Bold; }

    static readonly string[] IdxPal = { "000000","FFFFFF","FF0000","00FF00","0000FF","FFFF00","FF00FF","00FFFF","000000","FFFFFF","FF0000","00FF00","0000FF","FFFF00","FF00FF","00FFFF","800000","008000","000080","808000","800080","008080","C0C0C0","808080","9999FF","993366","FFFFCC","CCFFFF","660066","FF8080","0066CC","CCCCFF","000080","FF00FF","FFFF00","00FFFF","800080","800000","008080","0000FF","00CCFF","CCFFFF","CCFFCC","FFFF99","99CCFF","FF99CC","CC99FF","FFCC99","3366FF","33CCCC","99CC00","FFCC00","FF9900","FF6600","666699","969696","003366","339966","003300","333300","993300","993366","333399","333333" };

    static Color Tint(Color c, double tint)
    {
        if (Math.Abs(tint) < 0.0001) return c;
        double r = c.R / 255.0, g = c.G / 255.0, b = c.B / 255.0;
        double mx = Math.Max(r, Math.Max(g, b)), mn = Math.Min(r, Math.Min(g, b)), l = (mx + mn) / 2, h = 0, sat = 0;
        if (mx != mn)
        {
            double dd = mx - mn; sat = l > 0.5 ? dd / (2 - mx - mn) : dd / (mx + mn);
            if (mx == r) h = (g - b) / dd + (g < b ? 6 : 0); else if (mx == g) h = (b - r) / dd + 2; else h = (r - g) / dd + 4;
            h /= 6;
        }
        l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
        l = Math.Max(0, Math.Min(1, l));
        Func<double, double, double, double> hue = delegate (double p1, double q1, double t)
        {
            if (t < 0) t += 1; if (t > 1) t -= 1;
            if (t < 1.0 / 6) return p1 + (q1 - p1) * 6 * t; if (t < 0.5) return q1; if (t < 2.0 / 3) return p1 + (q1 - p1) * (2.0 / 3 - t) * 6; return p1;
        };
        double rr, gg, bb;
        if (sat == 0) { rr = gg = bb = l; }
        else { double q = l < 0.5 ? l * (1 + sat) : l + sat - l * sat, p0 = 2 * l - q; rr = hue(p0, q, h + 1.0 / 3); gg = hue(p0, q, h); bb = hue(p0, q, h - 1.0 / 3); }
        return Color.FromArgb((int)Math.Round(rr * 255), (int)Math.Round(gg * 255), (int)Math.Round(bb * 255));
    }

    Color[] ThemeColors()
    {
        Color[] th = new Color[12];
        string[] dflt = { "FFFFFF", "000000", "E7E6E6", "44546A", "5B9BD5", "ED7D31", "A5A5A5", "FFC000", "4472C4", "70AD47", "0563C1", "954F72" };
        for (int i = 0; i < 12; i++) th[i] = ColorTranslator.FromHtml("#" + dflt[i]);
        string tp = null; foreach (string k in z.Keys) if (k.StartsWith("xl/theme/theme", StringComparison.OrdinalIgnoreCase)) { tp = k; break; }
        if (tp == null) return th;
        string[] order = { "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink" };
        System.Xml.XmlDocument d = SgForm.Xml(z[tp]);
        foreach (System.Xml.XmlNode cs in d.GetElementsByTagName("clrScheme"))
            for (int i = 0; i < order.Length; i++)
                foreach (System.Xml.XmlNode n in cs.ChildNodes)
                {
                    if (n.LocalName != order[i]) continue;
                    foreach (System.Xml.XmlNode c in n.ChildNodes)
                    {
                        System.Xml.XmlElement ce = c as System.Xml.XmlElement; if (ce == null) continue;
                        string v = ce.GetAttribute("val"), lc = ce.GetAttribute("lastClr");
                        string hex = lc.Length == 6 ? lc : (v.Length == 6 ? v : "");
                        if (hex.Length == 6) { try { th[i] = ColorTranslator.FromHtml("#" + hex); } catch (Exception) { } }
                    }
                }
        return th;
    }

    Color? XmlColor(System.Xml.XmlElement ce, Color[] th)
    {
        if (ce == null) return null;
        double tint = 0; double.TryParse(ce.GetAttribute("tint"), NumberStyles.Float, CultureInfo.InvariantCulture, out tint);
        string rgb = ce.GetAttribute("rgb"); int n;
        if (rgb.Length == 8) { if (rgb.Substring(0, 2) == "00" && rgb == "00000000") return null; try { return Tint(Color.FromArgb(Convert.ToInt32(rgb.Substring(2, 2), 16), Convert.ToInt32(rgb.Substring(4, 2), 16), Convert.ToInt32(rgb.Substring(6, 2), 16)), tint); } catch (Exception) { return null; } }
        if (int.TryParse(ce.GetAttribute("theme"), out n) && n >= 0 && n < th.Length) return Tint(th[n], tint);
        if (int.TryParse(ce.GetAttribute("indexed"), out n) && n >= 0 && n < IdxPal.Length) return Tint(ColorTranslator.FromHtml("#" + IdxPal[n]), tint);
        return null;
    }

    List<XfStyle> StyleTable()
    {
        List<XfStyle> res = new List<XfStyle>();
        if (!z.ContainsKey("xl/styles.xml")) return res;
        Color[] th = ThemeColors();
        System.Xml.XmlDocument d = SgForm.Xml(z["xl/styles.xml"]);
        List<Color?> fills = new List<Color?>(); List<XfStyle> fonts = new List<XfStyle>();
        foreach (System.Xml.XmlNode fs in d.GetElementsByTagName("fills"))
            foreach (System.Xml.XmlNode f in fs.ChildNodes)
            {
                Color? col = null;
                foreach (System.Xml.XmlNode pf in f.ChildNodes)
                {
                    if (pf.LocalName != "patternFill" || ((System.Xml.XmlElement)pf).GetAttribute("patternType") != "solid") continue;
                    foreach (System.Xml.XmlNode fg in pf.ChildNodes) if (fg.LocalName == "fgColor") col = XmlColor(fg as System.Xml.XmlElement, th);
                }
                fills.Add(col);
            }
        foreach (System.Xml.XmlNode fs in d.GetElementsByTagName("fonts"))
            foreach (System.Xml.XmlNode f in fs.ChildNodes)
            {
                XfStyle x = new XfStyle();
                foreach (System.Xml.XmlNode c in f.ChildNodes)
                {
                    if (c.LocalName == "b") { string bv = ((System.Xml.XmlElement)c).GetAttribute("val"); x.Bold = bv != "0" && bv != "false"; }
                    else if (c.LocalName == "color") x.FontColor = XmlColor(c as System.Xml.XmlElement, th);
                }
                fonts.Add(x);
            }
        foreach (System.Xml.XmlNode cx in d.GetElementsByTagName("cellXfs"))
            foreach (System.Xml.XmlNode xf in cx.ChildNodes)
            {
                System.Xml.XmlElement e = xf as System.Xml.XmlElement; if (e == null || e.LocalName != "xf") continue;
                XfStyle r = new XfStyle(); int id;
                if (int.TryParse(e.GetAttribute("fillId"), out id) && id >= 0 && id < fills.Count) r.Fill = fills[id];
                if (int.TryParse(e.GetAttribute("fontId"), out id) && id >= 0 && id < fonts.Count) { r.FontColor = fonts[id].FontColor; r.Bold = fonts[id].Bold; }
                res.Add(r);
            }
        return res;
    }

    public Bitmap RenderLog(string tool, out string err)
    {
        err = "";
        System.Xml.XmlDocument d = Doc(LogSheet);
        List<XfStyle> xfSt = StyleTable();
        int nc = cDesc - cDate + 1;
        double[] wch = new double[nc]; for (int i = 0; i < nc; i++) wch[i] = 9;
        foreach (System.Xml.XmlNode cs in d.GetElementsByTagName("cols"))
            foreach (System.Xml.XmlNode cn in cs.ChildNodes)
            {
                System.Xml.XmlElement ce = cn as System.Xml.XmlElement; if (ce == null) continue;
                int mn, mx; double w;
                if (!int.TryParse(ce.GetAttribute("min"), out mn) || !int.TryParse(ce.GetAttribute("max"), out mx)) continue;
                if (!double.TryParse(ce.GetAttribute("width"), NumberStyles.Float, CultureInfo.InvariantCulture, out w)) continue;
                for (int c = Math.Max(mn, cDate); c <= Math.Min(mx, cDesc); c++) wch[c - cDate] = w;
            }
        int[] wpx = new int[nc]; for (int i = 0; i < nc; i++) wpx[i] = (int)Math.Max(48, Math.Min(620, wch[i] * 7 + 5));
        string dfmt = Family == "A1A2" ? "yyyy-MM-dd" : "yyyy/MM/dd";
        List<string[]> rows = new List<string[]>(); List<XfStyle[]> rf = new List<XfStyle[]>();
        string[] hdr = null; XfStyle[] hf = null;
        foreach (System.Xml.XmlNode n in SheetDataNode(d).ChildNodes)
        {
            System.Xml.XmlElement re = n as System.Xml.XmlElement; if (re == null || re.LocalName != "row") continue;
            int rn = RowOf(re);
            string[] t = new string[nc]; XfStyle[] f = new XfStyle[nc]; string tc = "";
            for (int i = 0; i < nc; i++) t[i] = "";
            foreach (System.Xml.XmlNode cn in re.ChildNodes)
            {
                System.Xml.XmlElement ce = cn as System.Xml.XmlElement; if (ce == null || ce.LocalName != "c") continue;
                int col = ColOfRef(ce.GetAttribute("r")); if (col < cDate || col > cDesc) continue;
                string tx = Text(ce);
                if (IsDateCell(ce) && ce.GetAttribute("t") != "s" && ce.GetAttribute("t") != "inlineStr")
                { double v; if (double.TryParse(tx, NumberStyles.Float, CultureInfo.InvariantCulture, out v)) { try { tx = new DateTime(1899, 12, 30).AddDays(v).ToString(dfmt, CultureInfo.InvariantCulture); } catch (Exception) { } } }
                t[col - cDate] = tx.Replace("\r", "").TrimEnd(new char[] { ' ', '\n' });
                int s; if (int.TryParse(ce.GetAttribute("s"), out s) && s >= 0 && s < xfSt.Count) f[col - cDate] = xfSt[s];
                if (col == cTool) tc = tx;
            }
            if (rn == 1) { hdr = t; hf = f; }
            else if (rn >= 2 && Regex.Replace(tc, @"\s", "").Equals(tool, StringComparison.OrdinalIgnoreCase)) { rows.Add(t); rf.Add(f); }
        }
        if (hdr == null) { err = "使用率檔的「" + LogSheet + "」找不到標題列。"; return null; }
        if (rows.Count == 0) { err = "使用率檔的「" + LogSheet + "」沒有機台 " + tool + " (請先按「寫入使用率」)。"; return null; }
        rows.Insert(0, hdr); rf.Insert(0, hf);
        Font font = new Font("Microsoft JhengHei UI", 10f), bold = new Font("Microsoft JhengHei UI", 10f, FontStyle.Bold);
        const TextFormatFlags fl = TextFormatFlags.WordBreak | TextFormatFlags.NoPadding | TextFormatFlags.Left | TextFormatFlags.VerticalCenter;
        int[] hpx = new int[rows.Count]; int total = 0, totalH = 0;
        for (int i = 0; i < nc; i++) total += wpx[i];
        for (int r = 0; r < rows.Count; r++)
        {
            int h = 26;
            for (int i = 0; i < nc; i++)
                if (rows[r][i].Length > 0) h = Math.Max(h, TextRenderer.MeasureText(rows[r][i], (r == 0 || (rf[r][i] != null && rf[r][i].Bold)) ? bold : font, new Size(wpx[i] - 10, 0), fl & ~TextFormatFlags.VerticalCenter).Height + 10);
            hpx[r] = h; totalH += h;
        }
        Bitmap bmp = new Bitmap(total + 1, totalH + 1);
        using (Graphics g = Graphics.FromImage(bmp))
        {
            g.Clear(Color.White);
            using (Pen pen = new Pen(Color.FromArgb(166, 166, 166)))
            {
                int y = 0;
                for (int r = 0; r < rows.Count; r++)
                {
                    int x = 0;
                    for (int i = 0; i < nc; i++)
                    {
                        Rectangle rc = new Rectangle(x, y, wpx[i], hpx[r]);
                        XfStyle xs = rf[r][i];
                        Color bg = xs != null && xs.Fill.HasValue ? xs.Fill.Value : Color.White;
                        Color fc = xs != null && xs.FontColor.HasValue ? xs.FontColor.Value : Color.Black;
                        bool bd = r == 0 || (xs != null && xs.Bold);
                        using (SolidBrush b = new SolidBrush(bg)) g.FillRectangle(b, rc);
                        g.DrawRectangle(pen, rc);
                        TextRenderer.DrawText(g, rows[r][i], bd ? bold : font, new Rectangle(x + 5, y + 2, wpx[i] - 10, hpx[r] - 4), fc, fl | (r == 0 ? TextFormatFlags.HorizontalCenter : 0));
                        x += wpx[i];
                    }
                    y += hpx[r];
                }
            }
        }
        return bmp;
    }

    public void Save(List<UsageEdit> edits)
    {
        ApplyToXml(edits);
        Dictionary<string, byte[]> parts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        List<string> changed = new List<string>();
        foreach (UsageEdit e in edits) if (!changed.Contains(e.Sheet)) changed.Add(e.Sheet);
        foreach (string sh in changed)
        {
            string sp = SgForm.SheetPathOf(z, sh);
            using (System.IO.MemoryStream ms = new System.IO.MemoryStream())
            {
                System.Xml.XmlWriterSettings st = new System.Xml.XmlWriterSettings(); st.Encoding = new UTF8Encoding(false);
                using (System.Xml.XmlWriter w = System.Xml.XmlWriter.Create(ms, st)) Doc(sh).Save(w);
                parts[sp] = ms.ToArray();
            }
        }
        // 開檔時重算公式 (「已使用」改了,加總/統計欄要跟著更新)
        System.Xml.XmlDocument wb = SgForm.Xml(z["xl/workbook.xml"]);
        System.Xml.XmlElement calc = null; System.Xml.XmlNode anchor = null;
        foreach (System.Xml.XmlNode n in wb.DocumentElement.ChildNodes)
        {
            if (n.LocalName == "calcPr") calc = (System.Xml.XmlElement)n;
            if (n.LocalName == "sheets" || n.LocalName == "functionGroups" || n.LocalName == "externalReferences" || n.LocalName == "definedNames") anchor = n;
        }
        if (calc == null && anchor != null) { calc = wb.CreateElement("calcPr", wb.DocumentElement.NamespaceURI); wb.DocumentElement.InsertAfter(calc, anchor); }
        if (calc != null) calc.SetAttribute("fullCalcOnLoad", "1");
        using (System.IO.MemoryStream ms = new System.IO.MemoryStream())
        {
            System.Xml.XmlWriterSettings st = new System.Xml.XmlWriterSettings(); st.Encoding = new UTF8Encoding(false);
            using (System.Xml.XmlWriter w = System.Xml.XmlWriter.Create(ms, st)) wb.Save(w);
            parts["xl/workbook.xml"] = ms.ToArray();
        }
        SgForm.PatchParts(Path, parts);
    }
}

// ===== 已供氣機台.xlsx (GD大表:機台碼 / GAS Name / 送氣狀態 / 送氣時間 / book更新狀態) =====
class SupRow
{
    public int Row;
    public string Tool = "", Gas = "", Status = "", DateText = "", BookState = "";
    public DateTime? Date;
    public bool IsAll, IsOther;                 // IsAll = GAS Name 空白 (整台);IsOther = 「其他氣體」(該機台沒另外列出的氣體)
    public List<string> Excl = new List<string>();   // 「其他氣體(除 X)」的 X
}

class SupExpand { public SupRow Row; public List<string> Gases = new List<string>(); }

class SupplyFile
{
    public const string SheetName = "GD大表";
    public string Path = "", FileName = "";
    public List<SupRow> Rows = new List<SupRow>();
    Dictionary<string, byte[]> z;
    List<string> ss = new List<string>();
    string sheetPath = "";
    System.Xml.XmlDocument doc;

    public static bool LooksLike(string path)
    {
        Dictionary<string, byte[]> zz = SgForm.ReadZip(path);
        if (!zz.ContainsKey("xl/workbook.xml")) return false;
        foreach (System.Xml.XmlNode n in SgForm.Xml(zz["xl/workbook.xml"]).GetElementsByTagName("sheet"))
            if (((System.Xml.XmlElement)n).GetAttribute("name").Replace(" ", "") == SheetName) return true;
        return false;
    }

    static int ColOfRef(string r) { int i = 0; while (i < r.Length && char.IsLetter(r[i])) i++; return SgForm.ColNum(r.Substring(0, i)); }
    static string ColLetters(int n) { string s = ""; while (n > 0) { int m = (n - 1) % 26; s = (char)('A' + m) + s; n = (n - 1) / 26; } return s; }

    string CellText(System.Xml.XmlElement c)
    {
        string t = c.GetAttribute("t");
        if (t == "inlineStr")
        {
            StringBuilder sb = new StringBuilder();
            foreach (System.Xml.XmlNode i1 in c.ChildNodes) if (i1.LocalName == "is") foreach (System.Xml.XmlNode x in i1.ChildNodes)
                    { if (x.LocalName == "t") sb.Append(x.InnerText); else if (x.LocalName == "r") foreach (System.Xml.XmlNode y in x.ChildNodes) if (y.LocalName == "t") sb.Append(y.InnerText); }
            return sb.ToString();
        }
        string v = "";
        foreach (System.Xml.XmlNode x in c.ChildNodes) if (x.LocalName == "v") v = x.InnerText;
        if (t == "s") { int i; return int.TryParse(v, out i) && i >= 0 && i < ss.Count ? ss[i] : ""; }
        return v;
    }

    public static SupplyFile Load(string path)
    {
        SupplyFile f = new SupplyFile();
        f.Path = path; f.FileName = System.IO.Path.GetFileName(path);
        f.z = SgForm.ReadZip(path);
        if (!f.z.ContainsKey("xl/workbook.xml")) throw new Exception("不是有效的 xlsx 檔。");
        if (f.z.ContainsKey("xl/sharedStrings.xml"))
            foreach (System.Xml.XmlNode si in SgForm.Xml(f.z["xl/sharedStrings.xml"]).GetElementsByTagName("si"))
            {
                StringBuilder sb = new StringBuilder();
                foreach (System.Xml.XmlNode t in si.ChildNodes)
                {
                    if (t.LocalName == "t") sb.Append(t.InnerText);
                    else if (t.LocalName == "r") foreach (System.Xml.XmlNode tt in t.ChildNodes) if (tt.LocalName == "t") sb.Append(tt.InnerText);
                }
                f.ss.Add(sb.ToString());
            }
        f.sheetPath = SgForm.SheetPathOf(f.z, SheetName);
        if (!f.z.ContainsKey(f.sheetPath)) throw new Exception("找不到分頁「" + SheetName + "」。");
        f.doc = SgForm.Xml(f.z[f.sheetPath]);
        foreach (System.Xml.XmlNode n in f.doc.GetElementsByTagName("row"))
        {
            System.Xml.XmlElement re = (System.Xml.XmlElement)n;
            int rn; int.TryParse(re.GetAttribute("r"), out rn);
            if (rn < 2) continue;
            SupRow r = new SupRow(); r.Row = rn;
            string dRaw = "";
            foreach (System.Xml.XmlNode cn in re.ChildNodes)
            {
                System.Xml.XmlElement ce = cn as System.Xml.XmlElement;
                if (ce == null || ce.LocalName != "c") continue;
                int col = ColOfRef(ce.GetAttribute("r")); string tx = f.CellText(ce).Trim();
                if (col == 1) r.Tool = Regex.Replace(tx, @"\s", "");
                else if (col == 2) r.Gas = tx;
                else if (col == 3) r.Status = tx;
                else if (col == 4) dRaw = tx;
                else if (col == 5) r.BookState = tx;
            }
            if (r.Tool.Length == 0 || Regex.IsMatch(r.Tool, @"^【.*】$")) continue;      // 區域橫列不是機台
            r.DateText = dRaw; r.Date = ParseDate(dRaw);
            if (r.Gas.Length == 0) r.IsAll = true;
            else if (r.Gas.StartsWith("其他氣體"))
            {
                r.IsOther = true;
                Match m = Regex.Match(r.Gas, @"除(.*?)[\)）]?$");
                if (m.Success)
                    foreach (string x in Regex.Split(m.Groups[1].Value.Trim('(', '（', ')', '）', ' '), @"[、,,\s]+"))
                        if (x.Trim().Length > 0) r.Excl.Add(x.Trim());
            }
            f.Rows.Add(r);
        }
        return f;
    }

    static DateTime? ParseDate(string v)
    {
        double d; v = (v ?? "").Trim();
        if (v.Length == 0) return null;
        if (double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out d) && d > 20000 && d < 80000) return new DateTime(1899, 12, 30).AddDays(d);
        Match m = Regex.Match(v, @"(\d{4})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*(\d{1,2})");
        if (m.Success) { try { return new DateTime(int.Parse(m.Groups[1].Value), int.Parse(m.Groups[2].Value), int.Parse(m.Groups[3].Value)); } catch (Exception) { } }
        return null;
    }

    static string TK(string s) { return Regex.Replace(s ?? "", "[^A-Za-z0-9]", "").ToUpperInvariant(); }

    // 這台機台的某個氣體,在檔案裡對應哪一列 (先找明確列的氣體,再找「其他氣體」,最後找整台)
    public SupRow Resolve(string tool, string gas)
    {
        string k = TK(tool);
        foreach (SupRow r in Rows) if (TK(r.Tool) == k && !r.IsAll && !r.IsOther && MainForm.GasBaseEqPublic(r.Gas, gas)) return r;
        foreach (SupRow r in Rows)
        {
            if (TK(r.Tool) != k || !r.IsOther) continue;
            bool ex = false;
            foreach (string x in r.Excl) if (MainForm.GasBaseEqPublic(x, gas)) ex = true;
            if (!ex) return r;
        }
        foreach (SupRow r in Rows) if (TK(r.Tool) == k && r.IsAll) return r;
        return null;
    }

    public bool HasTool(string tool) { string k = TK(tool); foreach (SupRow r in Rows) if (TK(r.Tool) == k) return true; return false; }

    public List<string> Tools()
    {
        List<string> l = new List<string>(); HashSet<string> seen = new HashSet<string>();
        foreach (SupRow r in Rows) if (seen.Add(TK(r.Tool))) l.Add(r.Tool);
        return l;
    }

    // 依 Book 的氣體名稱,把「整台 (GAS Name 空白)」與「其他氣體」展開成明確的氣體列
    public List<SupExpand> PlanExpand(Dictionary<string, List<string>> bookGas)
    {
        List<SupExpand> plan = new List<SupExpand>();
        HashSet<string> done = new HashSet<string>();
        foreach (SupRow r in Rows)
        {
            if (!r.IsAll && !r.IsOther) continue;
            string k = TK(r.Tool);
            List<string> bg;
            if (!bookGas.TryGetValue(k, out bg)) continue;
            if (!done.Add(k)) continue;           // 同一台有多個這種列時,只展開第一列
            SupExpand e = new SupExpand(); e.Row = r;
            foreach (string g in bg)
            {
                bool listed = false;
                foreach (SupRow o in Rows) if (TK(o.Tool) == k && !o.IsAll && !o.IsOther && MainForm.GasBaseEqPublic(o.Gas, g)) listed = true;
                if (r.IsOther) foreach (string x in r.Excl) if (MainForm.GasBaseEqPublic(x, g)) listed = true;
                if (!listed && !e.Gases.Contains(g)) e.Gases.Add(g);
            }
            if (e.Gases.Count > 0) plan.Add(e);
        }
        return plan;
    }

    System.Xml.XmlElement GetCell(System.Xml.XmlElement row, int col)
    {
        System.Xml.XmlNode before = null;
        foreach (System.Xml.XmlNode n in row.ChildNodes)
        {
            System.Xml.XmlElement ce = n as System.Xml.XmlElement;
            if (ce == null || ce.LocalName != "c") continue;
            int cc = ColOfRef(ce.GetAttribute("r"));
            if (cc == col) return ce;
            if (cc > col && before == null) before = n;
        }
        System.Xml.XmlElement c = doc.CreateElement("c", doc.DocumentElement.NamespaceURI);
        c.SetAttribute("r", ColLetters(col) + row.GetAttribute("r"));
        if (before != null) row.InsertBefore(c, before); else row.AppendChild(c);
        return c;
    }

    void SetInline(System.Xml.XmlElement c, string text)
    {
        while (c.HasChildNodes) c.RemoveChild(c.FirstChild);
        if (c.HasAttribute("t")) c.RemoveAttribute("t");
        string ns = doc.DocumentElement.NamespaceURI;
        c.SetAttribute("t", "inlineStr");
        System.Xml.XmlElement is1 = doc.CreateElement("is", ns), t = doc.CreateElement("t", ns);
        t.SetAttribute("space", "http://www.w3.org/XML/1998/namespace", "preserve");
        t.InnerText = text; is1.AppendChild(t); c.AppendChild(is1);
    }

    // 寫回原檔 (覆蓋):展開的列依序插入,後面的列號順延
    public void SaveExpand(List<SupExpand> plan)
    {
        Dictionary<int, SupExpand> map = new Dictionary<int, SupExpand>();
        foreach (SupExpand e in plan) map[e.Row.Row] = e;
        System.Xml.XmlNode sd = null;
        foreach (System.Xml.XmlNode n in doc.GetElementsByTagName("sheetData")) sd = n;
        List<System.Xml.XmlElement> rows = new List<System.Xml.XmlElement>();
        foreach (System.Xml.XmlNode n in sd.ChildNodes) { System.Xml.XmlElement e = n as System.Xml.XmlElement; if (e != null && e.LocalName == "row") rows.Add(e); }
        List<System.Xml.XmlElement> outRows = new List<System.Xml.XmlElement>();
        int shift = 0, lastRow = 0;
        foreach (System.Xml.XmlElement re in rows)
        {
            int rn; int.TryParse(re.GetAttribute("r"), out rn);
            SupExpand ex;
            if (map.TryGetValue(rn, out ex))
            {
                for (int k = 0; k < ex.Gases.Count; k++)
                {
                    System.Xml.XmlElement nr = (System.Xml.XmlElement)re.CloneNode(true);
                    SetInline(GetCell(nr, 2), ex.Gases[k]);
                    Renumber(nr, rn + shift + k);
                    outRows.Add(nr); lastRow = rn + shift + k;
                }
                shift += ex.Gases.Count - 1;
            }
            else { Renumber(re, rn + shift); outRows.Add(re); lastRow = rn + shift; }
        }
        outRows = Regroup(outRows);
        lastRow = outRows.Count == 0 ? 1 : int.Parse(outRows[outRows.Count - 1].GetAttribute("r"));
        sd.RemoveAll();
        foreach (System.Xml.XmlElement re in outRows) sd.AppendChild(re);
        foreach (System.Xml.XmlNode n in doc.GetElementsByTagName("dimension")) ((System.Xml.XmlElement)n).SetAttribute("ref", "A1:E" + lastRow);
        foreach (System.Xml.XmlNode n in doc.GetElementsByTagName("autoFilter")) ((System.Xml.XmlElement)n).SetAttribute("ref", "A1:E" + lastRow);
        Dictionary<string, byte[]> parts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        using (System.IO.MemoryStream ms = new System.IO.MemoryStream())
        {
            System.Xml.XmlWriterSettings st = new System.Xml.XmlWriterSettings(); st.Encoding = new UTF8Encoding(false);
            using (System.Xml.XmlWriter w = System.Xml.XmlWriter.Create(ms, st)) doc.Save(w);
            parts[sheetPath] = ms.ToArray();
        }
        SgForm.PatchParts(Path, parts);
    }

    // 機台碼第六位 → 區域 + 樓層:1、2 = A1 3F;3 = A1 5F;4、5 = A2 3F;6 = A2 5F;L = A3 3F;M = A3 5F;P = A3-2 3F;Q = A3-2 5F
    static readonly string[] AreaOrder = { "A1 3F", "A1 5F", "A2 3F", "A2 5F", "A3 3F", "A3 5F", "A3-2 3F", "A3-2 5F", "其他" };
    public static string AreaOf(string tool)
    {
        string t = Regex.Replace(tool ?? "", @"\s", "");
        if (t.Length < 6) return "其他";
        switch (char.ToUpperInvariant(t[5]))
        {
            case '1': case '2': return "A1 3F";
            case '3': return "A1 5F";
            case '4': case '5': return "A2 3F";
            case '6': return "A2 5F";
            case 'L': return "A3 3F";
            case 'M': return "A3 5F";
            case 'P': return "A3-2 3F";
            case 'Q': return "A3-2 5F";
        }
        return "其他";
    }

    string FirstCellText(System.Xml.XmlElement row)
    {
        foreach (System.Xml.XmlNode n in row.ChildNodes)
        {
            System.Xml.XmlElement ce = n as System.Xml.XmlElement;
            if (ce != null && ce.LocalName == "c" && ColOfRef(ce.GetAttribute("r")) == 1) return CellText(ce).Trim();
        }
        return "";
    }

    // 依區域/樓層重新排序,每區機台最上方插入一列「【區域】」橫列 (舊的橫列先拿掉再重建,重複按不會重複加)
    List<System.Xml.XmlElement> Regroup(List<System.Xml.XmlElement> rows)
    {
        List<System.Xml.XmlElement> res = new List<System.Xml.XmlElement>();
        if (rows.Count == 0) return res;
        System.Xml.XmlElement header = rows[0];
        Dictionary<string, List<System.Xml.XmlElement>> groups = new Dictionary<string, List<System.Xml.XmlElement>>();
        foreach (string a in AreaOrder) groups[a] = new List<System.Xml.XmlElement>();
        for (int i = 1; i < rows.Count; i++)
        {
            string tool = FirstCellText(rows[i]);
            if (Regex.IsMatch(tool, @"^【.*】$")) continue;
            groups[AreaOf(tool)].Add(rows[i]);
        }
        res.Add(header);
        int n = 2;
        foreach (string a in AreaOrder)
        {
            if (groups[a].Count == 0) continue;
            System.Xml.XmlElement band = (System.Xml.XmlElement)header.CloneNode(true);
            foreach (System.Xml.XmlNode c in band.ChildNodes)
            {
                System.Xml.XmlElement ce = c as System.Xml.XmlElement;
                if (ce == null || ce.LocalName != "c") continue;
                while (ce.HasChildNodes) ce.RemoveChild(ce.FirstChild);
                if (ce.HasAttribute("t")) ce.RemoveAttribute("t");
                if (ColOfRef(ce.GetAttribute("r")) == 1) SetInline(ce, "【" + a + "】");
            }
            Renumber(band, n++); res.Add(band);
            foreach (System.Xml.XmlElement r in groups[a]) { Renumber(r, n++); res.Add(r); }
        }
        return res;
    }

    // 「book更新狀態」欄 (E) 填 Y;rows = 檔案裡的列號
    public void MarkBookUpdated(List<int> rows)
    {
        Dictionary<int, string> m = new Dictionary<int, string>();
        foreach (int r in rows) m[r] = "Y";
        MarkStatus(m);
    }

    // 「book更新狀態」欄 (E):列號 → 文字 (空字串 = 清空)
    public void MarkStatus(Dictionary<int, string> want)
    {
        foreach (System.Xml.XmlNode n in doc.GetElementsByTagName("row"))
        {
            System.Xml.XmlElement re = (System.Xml.XmlElement)n;
            int rn; int.TryParse(re.GetAttribute("r"), out rn);
            string v;
            if (!want.TryGetValue(rn, out v)) continue;
            System.Xml.XmlElement ce = GetCell(re, 5);
            if (v.Length > 0) SetInline(ce, v);
            else { while (ce.HasChildNodes) ce.RemoveChild(ce.FirstChild); if (ce.HasAttribute("t")) ce.RemoveAttribute("t"); }
        }
        Dictionary<string, byte[]> parts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        using (System.IO.MemoryStream ms = new System.IO.MemoryStream())
        {
            System.Xml.XmlWriterSettings st = new System.Xml.XmlWriterSettings(); st.Encoding = new UTF8Encoding(false);
            using (System.Xml.XmlWriter w = System.Xml.XmlWriter.Create(ms, st)) doc.Save(w);
            parts[sheetPath] = ms.ToArray();
        }
        SgForm.PatchParts(Path, parts);
    }

    static void Renumber(System.Xml.XmlElement row, int n)
    {
        row.SetAttribute("r", n.ToString());
        foreach (System.Xml.XmlNode c in row.ChildNodes)
        {
            System.Xml.XmlElement ce = c as System.Xml.XmlElement;
            if (ce == null || ce.LocalName != "c") continue;
            ce.SetAttribute("r", ColLetters(ColOfRef(ce.GetAttribute("r"))) + n);
        }
    }
}

class CmpRow
{
    public string Status = "", Detail = "";
    public FormRow F; public PdfGroup G;
    public int BookRow;
    public string Chamber = "", Pressure = "", Flow = "", TakeNew = "";
    public bool Writable;
}

class MainForm : Form
{
    TabControl tabs;
    ComboBox cbScada, cbLoc, cbGas, cbStick, cbSupply;
    MultiCombo mcArea;
    FilterCombo fcGas;
    CheckBox chkPipe;
    Label lblPipe;
    const string NoChange = "(不變更)";
    const string DefaultSupply = "預排";   // 自動填寫分頁 Supply Status 的預設值
    const string AppVersion = "A 1.20";     // 版本顯示 (視窗右上角),改版時修改這裡
    TextBox tbToolQ, tbSupDate, tbSupTools;
    PdfDrawing pdf;                 // 匯入的單線圖
    List<string> pdfGases;          // 單線圖上的氣體 (GAS Name 只能選這些;null = 不限制)
    string lastFlowKey = "";
    ListView lvPdf;
    Label lblPdfInfo;
    StepBar stepBar;
    DropCard pdfCard;
    ComboBox cbField;
    CheckBox chkExact;
    ListView lvPts;
    Label lblPts, lblVer;
    string autoTool = "";
    CheckBox chkTee;
    NumericUpDown numTee;
    Panel pnlTee;
    List<TextBox> teeBoxes = new List<TextBox>();
    const string TeeSourceChamber = "V.P";   // 開Tee時,選中列的 Tool Chamber 固定填這個
    SearchCombo scSrc, scTgt;
    Label lblSrcInfo, lblTgtInfo;
    CheckBox chkRecalc;
    string updKey = "";
    string teeErr = "";
    string teeNote = "";
    TextBox tbPos;
    TextBox[] fb = new TextBox[10];
    TextBox tbMach { get { return fb[3]; } }
    ListBox lbCand;
    Label status;
    CheckBox chkTop;

    // 輸入格的灰色提示字 (輸入格是空的時候顯示,開始輸入就消失)
    static void SetCue(TextBox tb, string text)
    {
        Label lb = new Label { Text = text, AutoSize = true, ForeColor = Color.Gray, BackColor = Color.Transparent, Cursor = Cursors.IBeam, Location = new Point(0, 0) };
        lb.Click += delegate { tb.Focus(); };
        tb.Controls.Add(lb);
        EventHandler update = delegate { lb.Visible = tb.Text.Length == 0; };
        tb.TextChanged += update;
        update(null, null);
    }

    string lastKey = "";
    string autoMach = "";
    object lastWs;
    int lastStickCol;
    bool suppressSelect;
    bool rebuilding;
    bool fillDone;        // 單線圖上的氣體都已寫入 (步驟 3 打勾)
    bool autoGas;         // 匯入單線圖後,依序自動篩選每一種氣體
    bool stage1Done;      // 是否已按過「3. 先篩選一次」(必須先篩選,4、5 與找最近點才能使用)
    bool availHasArea, availHasGas;
    List<string[]> avail = new List<string[]>();   // 可選的點位列:{Scada, Location, Area, Gas} (Supply Status 為「空」的列)
    List<Cand> pool = new List<Cand>();

    static readonly string[] FillHeaders = {
        "DEPT", "Source /Tool Code", "Tool Chamber", "機台柱位", "Tool Pressure(kg/cm2)",
        "Tool Max Flow (LPM)", "EQ(K)", "承商排點日期", "排點廠商", "ODD Date" };
    static readonly string[] FillCues = { "DF", "KOXDL12300", "Mainframe", "4/T", "", "", "160S_Ramp", "261011", "", "261011" };
    const string FixedVendor = "錸恩帕斯";

    public MainForm()
    {
        Text = "SG填表器";     // 視窗標題不顯示版本 (版本在右下角)
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
        Font = new Font("Microsoft JhengHei UI", 10f);
        BackColor = Ui.Bg; ForeColor = Ui.Txt;
        AutoScaleMode = AutoScaleMode.None;
        FormBorderStyle = FormBorderStyle.Sizable;        // 橫式、可縮放
        MaximizeBox = true;
        StartPosition = FormStartPosition.CenterScreen;
        ClientSize = new Size(1060, 900);
        TopMost = true;

        tabs = new TabControlEx { Location = new Point(8, 6), Size = new Size(1044, 782), Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom, DrawMode = TabDrawMode.OwnerDrawFixed, ItemSize = new Size(100, 30), SizeMode = TabSizeMode.Fixed, Padding = new Point(6, 4) };
        tabs.DrawItem += DrawTab;
        TabPage tpM = new TabPage("篩選填寫");
        TabPage tpP = new TabPage("點位 / 表單");
        TabPage tpU = new TabPage("更新資訊");
        TabPage tpD = new TabPage("單線圖");        // 單線圖頁已取消:只保留辨識用的內部物件,不顯示
        tabs.TabPages.Add(tpM);
        tabs.TabPages.Add(tpP);
        tabs.TabPages.Add(tpU);
        foreach (TabPage tp0 in tabs.TabPages) { tp0.UseVisualStyleBackColor = false; tp0.BackColor = Ui.Bg; }
        Controls.Add(tabs);
        BuildMainPage(tpM);
        BuildDataPage(tpP);
        BuildUpdateTab(tpU);
        BuildPdfTab(tpD);
        if (fb[1] != null) fb[1].TextChanged += delegate { SyncUsageFields(); };
        if (fb[7] != null) fb[7].TextChanged += delegate { UpdateMailPreview(); SyncUsageFields(); };     // 排點日期改了,標題預覽跟著變
        foreach (TabPage tp2 in tabs.TabPages) if (tp2 != tpM && tp2 != tpP && tp2 != tpU) RoundBox.WrapChildren(tp2);
        StretchPages();
        foreach (TabPage tp1 in tabs.TabPages) if (tp1 != tpM && tp1 != tpP && tp1 != tpU) foreach (Control c1 in tp1.Controls) c1.Top += 12;   // 頁面上方多留空間
        foreach (TabPage tp3 in tabs.TabPages) if (tp3 != tpM && tp3 != tpP && tp3 != tpU) CenterPage(tp3);       // 其他頁維持原樣,在寬視窗中置中

        // 版本顯示在標籤列右側 (先建好所有控制項,最後一起依螢幕縮放放大)
        lblVer = new Label
        {
            Text = AppVersion, AutoSize = false, TextAlign = ContentAlignment.MiddleRight,
            Location = new Point(1006, 870), Size = new Size(54, 22), Anchor = AnchorStyles.Bottom | AnchorStyles.Right,
            ForeColor = Ui.Muted, BackColor = Color.Transparent
        };
        Controls.Add(lblVer);
        lblVer.BringToFront();
        lblVer.Cursor = Cursors.Hand;
        lblVer.Click += delegate { StartUpdateCheck(true); };       // 點版本號 = 立即檢查更新
        Shown += delegate { StartUpdateCheck(false); };             // 開啟後背景檢查一次 (失敗不打擾)
        updTip = new ToolTip();
        updTip.SetToolTip(lblVer, "點一下立即檢查更新");
        updTimer = new Timer { Interval = 30000 };                  // 30 秒後再檢查一次 (開機時網路可能還沒好),之後每 20 分鐘一次
        updTimer.Tick += delegate { updTimer.Interval = 20 * 60 * 1000; StartUpdateCheck(false); };
        updTimer.Start();

        status = new StatusBanner { Location = new Point(8, 796), Size = new Size(1044, 66), ForeColor = Color.DimGray, Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right };
        status.Text = "請把 Book xlsx 拖進視窗開始 (直接讀檔,不需要開 Excel)。";
        Controls.Add(status);

        chkTop = new RoundCheck { Text = "視窗置頂 (浮在 Excel 上方)", Checked = true, Location = new Point(14, 870), AutoSize = true, Anchor = AnchorStyles.Bottom | AnchorStyles.Left };
        chkTop.CheckedChanged += delegate { TopMost = chkTop.Checked; };
        Controls.Add(chkTop);

        tabs.SelectedIndexChanged += delegate { RefreshSteps(); };
        tabs.SelectedIndexChanged += delegate
        {
            string tool = fb[1].Text.Trim();
            if (tabs.SelectedIndex == 1 && cbField.SelectedIndex == 0 && tool.Length > 0 && (tbToolQ.Text.Length == 0 || tbToolQ.Text == autoTool))
            { tbToolQ.Text = tool; autoTool = tool; }
        };
        tabs.SelectedIndexChanged += delegate
        {
            if (tabs.SelectedIndex != 2) return;
            if (tbSupTools.Text.Trim().Length == 0 && fb[1].Text.Trim().Length > 0) tbSupTools.Text = fb[1].Text.Trim();
            try { if (updKey != SheetData.SheetKey()) LoadUpdateRows(); }
            catch (Exception e) { SetStatus(false, Xl.Msg(e)); }
        };
        Shown += delegate { Run(delegate { ReloadLists(); }); };
        Activated += delegate
        {
            try { if (SheetData.SheetKey() != lastKey) ReloadLists(); }
            catch (Exception e) { SetStatus(false, Xl.Msg(e)); }
        };
        tabs.SelectedIndexChanged += delegate
        {
            if (tabs.SelectedIndex == 0) { try { ApplyPdfFlow(false); } catch (Exception) { } }
            if (tabs.SelectedIndex == 0 && (tbMach.Text.Length == 0 || tbMach.Text == autoMach) && tbPos.Text.Trim().Length > 0)
            { tbMach.Text = tbPos.Text.Trim(); autoMach = tbMach.Text; }
        };
        ScaleUi();
    }

    // 內容寬度由 378 拉到 424,讓每一頁向右滿版
    // 其他頁維持固定寬度,在寬視窗中置中 (跟著視窗縮放時保持在中間)
    void CenterPage(TabPage tp)
    {
        Panel host = new Panel { Dock = DockStyle.Fill };
        List<Control> kids = new List<Control>();
        foreach (Control c in tp.Controls) kids.Add(c);
        int w = 0;
        foreach (Control c in kids) w = Math.Max(w, c.Right);
        foreach (Control c in kids) { tp.Controls.Remove(c); host.Controls.Add(c); }
        tp.Controls.Add(host);
        int baseW = w;
        EventHandler lay = delegate
        {
            int off = Math.Max(0, (host.ClientSize.Width - baseW) / 2);
            foreach (Control c in kids) c.Left = c.Left - (int)(c.Tag is int ? (int)c.Tag : 0) + off;
            foreach (Control c in kids) c.Tag = off;
        };
        host.Resize += lay;
        lay(null, EventArgs.Empty);
    }

    void StretchPages()
    {
        double k = 424.0 / 378.0;
        foreach (TabPage tp in tabs.TabPages)
            foreach (Control c in tp.Controls)
            {
                if (tp.Text == "更新資訊" || tp.Text == "點位 / 表單") break;
                if (c.Right > 420) continue;      // 已經是滿版寬度
                c.Left = 12 + (int)Math.Round((c.Left - 12) * k);
                c.Width = (int)Math.Round(c.Width * k);
            }
        SetCols(lvPdf, new int[] { 56, 48, 136, 90, 65 });
    }
    static void SetCols(ListView lv, int[] w)
    { if (lv != null) for (int i = 0; i < w.Length && i < lv.Columns.Count; i++) lv.Columns[i].Width = w[i]; }

    // 依螢幕縮放倍率放大整個畫面 (高解析螢幕上保持清晰,不被 Windows 拉伸變糊)
    void ScaleUi()
    {
        float s = Ui.S;
        if (s <= 1.01f) return;
        SuspendLayout();
        Scale(new SizeF(s, s));
        ClientSize = new Size(Ui.P(1060), Ui.P(900));
        MinimumSize = new Size(Ui.P(1000) + (Size.Width - ClientSize.Width), Ui.P(700) + (Size.Height - ClientSize.Height));
        tabs.ItemSize = new Size(Ui.P(100), Ui.P(30));
        foreach (ListView lv in new ListView[] { lvPdf, lvPts, lvForm })
            if (lv != null) foreach (ColumnHeader ch in lv.Columns) ch.Width = Ui.P(ch.Width);
        ResumeLayout(true);
    }

    void DrawTab(object sender, DrawItemEventArgs e)
    {
        TabControl tc = (TabControl)sender;
        bool sel = e.Index == tc.SelectedIndex;
        Rectangle r = tc.GetTabRect(e.Index);
        using (SolidBrush b = new SolidBrush(Ui.Bg)) e.Graphics.FillRectangle(b, r.X - 2, r.Y - 2, r.Width + 4, r.Height + 2);
        using (Font f = new Font("Microsoft JhengHei UI", 8.5f, sel ? FontStyle.Bold : FontStyle.Regular))
            TextRenderer.DrawText(e.Graphics, tc.TabPages[e.Index].Text, f, r, sel ? Ui.Teal : Ui.Muted,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        if (sel) using (SolidBrush ub = new SolidBrush(Ui.Teal)) e.Graphics.FillRectangle(ub, r.X + 8, r.Bottom - 3, r.Width - 16, 3);
    }

    void RefreshSteps()
    {
        if (stepBar == null) return;
        int ti = tabs.SelectedIndex;
        stepBar.Current = ti == 0 ? 0 : ti == 1 ? (usagePicDone ? 2 : 1) : -1;
        stepBar.Done[0] = fillDone;
        stepBar.Done[1] = usagePicDone;
        stepBar.Done[2] = form != null;
        stepBar.Invalidate();
    }

    static Label L(string t, int x, int y)
    { return new Label { Text = t, Location = new Point(x, y), AutoSize = true }; }

    ComboBox Combo(int x, int y, int w)
    {
        return new RoundCombo { Location = new Point(x, y), Size = new Size(w, 28), DropDownStyle = ComboBoxStyle.DropDownList };
    }

    // ===== 新版主頁:橫式、可縮放。最上面拖曳 TUMs / Book / 使用率,中間篩選與填寫,下面是 Book 點位清單 =====
    DropCard topTums, topBook, topUsage;
    ListView lvBook;
    bool suppressBook;
    Label lblHint;
    Button btnOpenBook;
    void UpdateOpenBtn() { if (btnOpenBook != null) btnOpenBook.Visible = OfflineBook.Path.Length > 0 || fillDone; }

    // 一格 = 上面標題、下面欄位;隨視窗寬度縮放
    static Control Cell(string text, Control box, int boxH)
    {
        Panel pn = new Panel { Size = new Size(100, 22 + boxH), Dock = DockStyle.Fill, Margin = new Padding(4, 0, 4, 0) };
        Label lb = new Label { Text = text, Location = new Point(0, 0), AutoSize = true, ForeColor = Ui.Txt };
        box.Location = new Point(0, 22); box.Size = new Size(100, boxH);
        box.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top;
        pn.Controls.Add(lb); pn.Controls.Add(box);
        return pn;
    }

    void BuildMainPage(TabPage p)
    {
        TableLayoutPanel root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 7, Padding = new Padding(4, 4, 4, 0) };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 78));     // 三張拖曳卡片
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 98));     // 篩選
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 150));    // 填寫 (一列 5 格)
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 58));     // VMBStick / 寫入
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 58));     // 更新點位 (來源 → 目標,執行移動)
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 26));     // 清單標題
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));     // 清單
        p.Controls.Add(root);

        // --- 第 1 列:三張拖曳卡片 ---
        TableLayoutPanel cards = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1, Margin = new Padding(0) };
        for (int i = 0; i < 3; i++) cards.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.333f));
        topTums = new DropCard { Dock = DockStyle.Fill, Margin = new Padding(4), Title = "拖入 TUMs xlsx", Hint = "客戶表單 (讀 SG 分頁、辨識單線圖)", Badge = "TUMs", DoneHint = "已讀取,可再拖入更換" };
        topTums.Click += delegate { Run(delegate { ImportPdf(null); }); };
        topBook = new DropCard { Dock = DockStyle.Fill, Margin = new Padding(4), Title = "拖入 Book xlsx", Hint = "TAKE OFF BOOK", Badge = "BOOK", DoneHint = "已讀取,可再拖入更換" };
        topBook.Click += delegate { Run(delegate { ImportBook(null); }); };
        topUsage = new DropCard { Dock = DockStyle.Fill, Margin = new Padding(4), Title = "拖入使用率 xlsx", Hint = "A1A2 / A3 / A3-2", Badge = "XLS", DoneHint = "已讀取,可再拖入更換" };
        topUsage.Click += delegate { Run(delegate { ImportUsage(null); }); };
        cards.Controls.Add(topTums, 0, 0); cards.Controls.Add(topBook, 1, 0); cards.Controls.Add(topUsage, 2, 0);
        root.Controls.Add(cards, 0, 0);

        // --- 第 2 列:篩選 ---
        TableLayoutPanel flt = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 5, RowCount = 2, Margin = new Padding(0) };
        float[] fw = { 20, 20, 22, 22, 16 };
        foreach (float w in fw) flt.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, w));
        flt.RowStyles.Add(new RowStyle(SizeType.Absolute, 52)); flt.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));
        cbScada = Combo(0, 0, 100);
        cbLoc = Combo(0, 0, 100);
        cbScada.SelectedIndexChanged += delegate { ResetStage1(); AutoStage1(); };
        cbLoc.SelectedIndexChanged += delegate { ResetStage1(); AutoStage1(); };
        mcArea = new MultiCombo { Size = new Size(100, 28) };
        cbGas = new RoundCombo { Size = new Size(100, 28) };
        fcGas = new FilterCombo(cbGas);
        cbGas.Leave += delegate
        {
            if (!stage1Done || !fcGas.Invalid) return;
            string typed = fcGas.FirstInvalid();
            Run(delegate { SetStatus(false, "GAS Name「" + typed + "」不在清單中。" + DiagnoseGas(typed)); });
        };
        cbGas.Leave += delegate { try { ApplyPdfFlow(false); } catch (Exception) { } };
        mcArea.Changed += delegate { if (stage1Done && !rebuilding) UpdateGasList(); };
        tbPos = new TextBox { Size = new Size(100, 28) };
        tbPos.KeyDown += delegate (object s2, KeyEventArgs e2)
        { if (e2.KeyCode == Keys.Enter) { e2.SuppressKeyPress = true; Run(FindNearest); } };
        flt.Controls.Add(Cell("1. VMB Scada Status", cbScada, 28), 0, 0);
        flt.Controls.Add(Cell("2. Tool Location", cbLoc, 28), 1, 0);
        flt.Controls.Add(Cell("4. VMB Area (可多選)", mcArea, 28), 2, 0);
        flt.Controls.Add(Cell("5. GAS Name (可多個,空白或逗號分開)", cbGas, 28), 3, 0);
        flt.Controls.Add(Cell("6. 柱位 (6/t、6.5/f、65f0)", RoundBox.Box(tbPos), 28), 4, 0);
        FlowLayoutPanel fbtn = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = true, Margin = new Padding(0), Padding = new Padding(4, 4, 0, 0) };
        Button b2 = new RoundButton { Text = "篩選並找最近點", Size = new Size(130, 32), Margin = new Padding(0, 0, 8, 0) };
        b2.Click += delegate { Run(FindNearest); };
        Button clear = new RoundButton { Text = "清除篩選", Tint = Color.FromArgb(0xFF, 0xF0, 0xA8), Size = new Size(88, 32), Margin = new Padding(0, 0, 8, 0) };
        clear.Click += delegate { Run(ClearFilter); };
        Button reload = new RoundButton { Text = "重新讀取資料", Size = new Size(108, 32), Margin = new Padding(0, 0, 8, 0) };
        reload.Click += delegate { Run(delegate { ReloadLists(); SetStatus(true, "已重新讀取資料。"); }); };
        Button btnToolFilter = new RoundButton { Text = "篩選機台碼", Size = new Size(100, 32), Margin = new Padding(0, 0, 8, 0) };
        btnToolFilter.Click += delegate { Run(ShowToolRows); };
        Button copy = new RoundButton { Text = "複製機台碼", Size = new Size(100, 32), Margin = new Padding(0, 0, 8, 0) };
        copy.Click += delegate
        {
            string tool = fb[1].Text.Trim();
            if (tool.Length == 0) { SetStatus(false, "沒有可複製的機台碼 (Source /Tool Code 是空的)。"); return; }
            try { Clipboard.SetText(tool); } catch (Exception) { SetStatus(false, "複製失敗,請再試一次。"); return; }
            SetStatus(true, "已複製機台碼:" + tool);
        };
        btnOpenBook = new RoundButton { Text = "打開檔案", Size = new Size(90, 32), Margin = new Padding(0, 0, 8, 0), Visible = false, Primary = true };
        btnOpenBook.Click += delegate
        {
            string path = OfflineBook.Path;
            if (path.Length == 0 || !System.IO.File.Exists(path)) { SetStatus(false, "找不到 Book 檔案。"); return; }
            try { System.Diagnostics.Process.Start(path); SetStatus(true, "已開啟 " + System.IO.Path.GetFileName(path) + "。"); }
            catch (Exception ex) { SetStatus(false, "開啟失敗:" + ex.Message); }
        };
        Button chkArea = new RoundButton { Text = "檢查 Area", Size = new Size(88, 32), Margin = new Padding(0, 0, 8, 0) };
        chkArea.Click += delegate { Run(CheckArea); };
        Button chkRemBtn = new RoundButton { Text = "檢查已移除機台", Size = new Size(120, 32), Margin = new Padding(0, 0, 8, 0) };
        chkRemBtn.Click += delegate { Run(CheckRemoved); };
        lblHint = new Label { Text = "3. 另固定篩 Supply Status =「空」(空白也算)", AutoSize = true, ForeColor = Color.FromArgb(33, 115, 70), Font = new Font("Microsoft JhengHei UI", 8.5f), Margin = new Padding(0, 8, 0, 0) };
        fbtn.Controls.Add(clear); fbtn.Controls.Add(reload); fbtn.Controls.Add(lblHint);
        flt.Controls.Add(fbtn, 0, 1); flt.SetColumnSpan(fbtn, 4);
        b2.Anchor = AnchorStyles.Right | AnchorStyles.Top; b2.Margin = new Padding(0, 4, 4, 0);
        flt.Controls.Add(b2, 4, 1);
        // 兩個檢查放在視窗右上角
        chkRemBtn.Anchor = AnchorStyles.Top | AnchorStyles.Right; chkRemBtn.Location = new Point(1052 - 124, 12); chkRemBtn.Size = new Size(124, 30);
        chkArea.Anchor = AnchorStyles.Top | AnchorStyles.Right; chkArea.Location = new Point(1052 - 124 - 8 - 92, 12); chkArea.Size = new Size(92, 30);
        Controls.Add(chkRemBtn); Controls.Add(chkArea); chkRemBtn.BringToFront(); chkArea.BringToFront();
        tabs.SelectedIndexChanged += delegate { bool onMain = tabs.SelectedIndex == 0; chkRemBtn.Visible = onMain; chkArea.Visible = onMain; };
        root.Controls.Add(flt, 0, 1);

        // --- 第 3 列:自動填寫 ---
        TableLayoutPanel fill = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 5, RowCount = 3, Margin = new Padding(0) };
        for (int i = 0; i < 5; i++) fill.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 20));
        fill.RowStyles.Add(new RowStyle(SizeType.Absolute, 52)); fill.RowStyles.Add(new RowStyle(SizeType.Absolute, 52)); fill.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
        cbStick = new RoundCombo { Size = new Size(100, 28) };
        cbStick.DropDownStyle = ComboBoxStyle.DropDown;        // 可手動打字篩選
        cbStick.TextUpdate += delegate { StickTyped(); };
        cbStick.Leave += delegate { StickLeave(); };
        cbStick.KeyDown += delegate (object s2, KeyEventArgs e2)
        {
            if (e2.KeyCode == Keys.Enter && !cbStick.DroppedDown)
            { e2.SuppressKeyPress = true; Run(delegate { TryResolveTyped(); }); }
        };
        cbStick.FormattingEnabled = true;
        cbStick.Format += delegate (object s3, ListControlConvertEventArgs e3)
        { Cand c = e3.ListItem as Cand; if (c != null) e3.Value = c.Label(); };
        cbStick.SelectedIndexChanged += delegate
        {
            if (suppressSelect) return;
            Cand c = cbStick.SelectedItem as Cand;
            UpdatePipePreview();
            if (c == null) return;
            suppressSelect = true;
            lbCand.SelectedIndex = -1;
            int gi = candRanked.IndexOf(c.Grp);
            if (gi >= 0 && gi / CandPageSize != candPage) ShowCandPage(gi / CandPageSize, false);      // 選的閥箱在別頁:翻到那一頁
            for (int i = 0; i < lbCand.Items.Count; i++)
                if (object.ReferenceEquals(lbCand.Items[i], c.Grp)) { lbCand.SelectedIndex = i; break; }
            suppressSelect = false;
            SelectBookRow(c);
            Run(delegate { GoToStick(c); });
        };
        // VMBStick 與 寫入/清除:放在閥箱清單上方
        TableLayoutPanel srow = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = new Padding(0) };
        srow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); srow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 530));
        srow.Controls.Add(Cell("VMBStick (填在哪一列):打字篩選,或輸入 Code-Stick", cbStick, 28), 0, 0);
        FlowLayoutPanel gob = new FlowLayoutPanel { Dock = DockStyle.Fill, Margin = new Padding(0), Padding = new Padding(4, 22, 0, 0) };
        Button go = new RoundButton { Text = "寫入", Size = new Size(70, 32), Margin = new Padding(0, 0, 8, 0) };
        go.Click += delegate { Run(ApplyFill); };
        Button clearBtn = new RoundButton { Text = "清除填寫", Size = new Size(90, 32), Margin = new Padding(0, 0, 8, 0) };
        clearBtn.Click += delegate { Run(ClearFill); };
        gob.Controls.Add(go); gob.Controls.Add(clearBtn); gob.Controls.Add(btnToolFilter); gob.Controls.Add(copy); gob.Controls.Add(btnOpenBook);
        srow.Controls.Add(gob, 1, 0);

        for (int i = 0; i < FillHeaders.Length; i++)
        {
            TextBox tb = new TextBox { Size = new Size(100, 28) };
            if (i == 8) { tb.Text = FixedVendor; tb.ReadOnly = true; tb.BackColor = Ui.Inset; }
            else if (FillCues[i].Length > 0) SetCue(tb, FillCues[i]);
            if (i == 7 || i == 9)      // 承商排點日期、ODD Date:輸入 261011 離開欄位時自動變成 2026/10/11
            {
                TextBox tbd = tb;
                tbd.Leave += delegate { string nd = NormalizeDate(tbd.Text.Trim()); if (nd != null) tbd.Text = nd; };
            }
            fb[i] = tb;
        }
        // 第 1 列:DEPT / Tool Code / Tool Chamber / 機台柱位 / EQ(K)
        int[] rowA = { 0, 1, 2, 3, 6 };
        for (int c = 0; c < 5; c++) fill.Controls.Add(Cell(FillHeaders[rowA[c]], RoundBox.Box(fb[rowA[c]]), 28), c, 0);
        // 第 2 列:壓力 / 流量 / ODD / 排點日期 / [廠商 | 預排]
        int[] rowB = { 4, 5, 9, 7 };
        for (int c = 0; c < 4; c++) fill.Controls.Add(Cell(FillHeaders[rowB[c]], RoundBox.Box(fb[rowB[c]]), 28), c, 1);
        TextBox tbSup = new TextBox { Size = new Size(100, 28), Text = DefaultSupply, ReadOnly = true, BackColor = Ui.Inset };
        TableLayoutPanel half = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = new Padding(0) };
        half.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); half.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        half.Controls.Add(Cell("排點廠商", RoundBox.Box(fb[8]), 28), 0, 0);
        half.Controls.Add(Cell("預排", RoundBox.Box(tbSup), 28), 1, 0);
        fill.Controls.Add(half, 4, 1);
        // 機台柱位 與 6. 柱位 同步:填哪一格,另一格一起顯示
        fb[3].TextChanged += delegate { if (tbPos.Text != fb[3].Text) tbPos.Text = fb[3].Text; };
        tbPos.TextChanged += delegate { if (fb[3].Text != tbPos.Text) fb[3].Text = tbPos.Text; };
        cbSupply = new RoundCombo { Size = new Size(100, 28), DropDownStyle = ComboBoxStyle.DropDown, Visible = false };      // 固定寫入「預排」,不顯示
        cbSupply.Items.Add(DefaultSupply); cbSupply.Text = DefaultSupply;

        // 開Tee
        FlowLayoutPanel teeRow = new FlowLayoutPanel { Dock = DockStyle.Fill, Margin = new Padding(0), Padding = new Padding(4, 6, 0, 0), WrapContents = false };
        chkTee = new RoundCheck { Text = "開Tee", AutoSize = true, Margin = new Padding(0, 4, 10, 0) };
        Label lblTee = new Label { Text = "數量", AutoSize = true, Margin = new Padding(0, 8, 4, 0) };
        numTee = new NumericUpDown { Minimum = 0, Maximum = 12, Value = 3, Size = new Size(60, 28), Enabled = false, Margin = new Padding(0, 2, 12, 0) };
        Label lblTeeHint = new Label { Text = "各 Tee 的 Tool Chamber:", AutoSize = true, Margin = new Padding(0, 8, 6, 0), ForeColor = Color.DimGray, Font = new Font("Microsoft JhengHei UI", 8.5f) };
        pnlTee = new FlowLayoutPanel { Size = new Size(560, 34), Margin = new Padding(0), WrapContents = false, Visible = false };
        chkTee.CheckedChanged += delegate
        {
            numTee.Enabled = chkTee.Checked;
            fb[2].Enabled = !chkTee.Checked;      // 開Tee時,上方的 Tool Chamber 不可填寫
            pnlTee.Visible = chkTee.Checked;
            RebuildTeeBoxes();
        };
        numTee.ValueChanged += delegate { RebuildTeeBoxes(); };
        numTee.Leave += delegate { RebuildTeeBoxes(); };
        teeRow.Controls.Add(chkTee); teeRow.Controls.Add(lblTee); teeRow.Controls.Add(numTee); teeRow.Controls.Add(lblTeeHint); teeRow.Controls.Add(pnlTee);
        fill.Controls.Add(teeRow, 0, 2); fill.SetColumnSpan(teeRow, 5);

        // 管線長度:預設自動填入 (差值 + 12~16,取 4 的倍數),不在畫面顯示
        chkPipe = new RoundCheck { Text = "自動填入管線長度", Checked = true };
        lblPipe = new Label();
        root.Controls.Add(fill, 0, 2);
        root.Controls.Add(srow, 0, 3);

        // 更新點位:把「來源」點位的資料搬到「目標」點位 (原本在更新資訊頁)
        TableLayoutPanel mrow = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 5, RowCount = 1, Margin = new Padding(4, 0, 0, 0) };
        mrow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); mrow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        mrow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 100)); mrow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 96)); mrow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 124));
        Font mf = new Font("Microsoft JhengHei UI", 9f);
        lblSrcInfo = new Label { AutoSize = true, ForeColor = Color.DimGray, Font = new Font("Microsoft JhengHei UI", 8.5f), Margin = new Padding(8, 3, 0, 0) };
        lblTgtInfo = new Label { AutoSize = true, ForeColor = Color.DimGray, Font = new Font("Microsoft JhengHei UI", 8.5f), Margin = new Padding(8, 3, 0, 0) };
        ComboBox mc1 = new RoundCombo { Dock = DockStyle.Fill, Margin = new Padding(0) };
        ComboBox mc2 = new RoundCombo { Dock = DockStyle.Fill, Margin = new Padding(0) };
        scSrc = new SearchCombo(mc1); scTgt = new SearchCombo(mc2);
        for (int k = 0; k < 2; k++)
        {
            TableLayoutPanel mc = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Margin = new Padding(0, 0, 8, 0) };
            mc.RowStyles.Add(new RowStyle(SizeType.Absolute, 22)); mc.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            FlowLayoutPanel tl = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = new Padding(0) };
            tl.Controls.Add(new Label { Text = k == 0 ? "更新點位 來源 (搬出)" : "更新點位 目標 (搬入)", AutoSize = true, ForeColor = Ui.Txt, Font = mf, Margin = new Padding(0, 3, 0, 0) });
            tl.Controls.Add(k == 0 ? lblSrcInfo : lblTgtInfo);
            mc.Controls.Add(tl, 0, 0); mc.Controls.Add(k == 0 ? mc1 : mc2, 0, 1);
            mrow.Controls.Add(mc, k, 0);
        }
        chkRecalc = new RoundCheck { Text = "管長重算", Checked = true, AutoSize = true, Anchor = AnchorStyles.Top | AnchorStyles.Left, Margin = new Padding(0, 28, 0, 0) };
        mrow.Controls.Add(chkRecalc, 2, 0);
        mc1.TextChanged += delegate { UpdateInfos(); }; mc1.SelectedIndexChanged += delegate { UpdateInfos(); };
        mc2.TextChanged += delegate { UpdateInfos(); }; mc2.SelectedIndexChanged += delegate { UpdateInfos(); };
        Button goMove = new RoundButton { Text = "執行移動", Size = new Size(88, 32), Margin = new Padding(0, 20, 8, 0), Primary = true };
        goMove.Click += delegate { Run(RunMove); };
        Button reloadMove = new RoundButton { Text = "重新讀取清單", Size = new Size(116, 32), Margin = new Padding(0, 20, 0, 0) };
        reloadMove.Click += delegate { Run(LoadUpdateRows); };
        mrow.Controls.Add(goMove, 3, 0); mrow.Controls.Add(reloadMove, 4, 0);
        root.Controls.Add(mrow, 0, 4);

        // --- 第 4 列:清單標題與翻頁 ---
        Panel head = new Panel { Dock = DockStyle.Fill, Margin = new Padding(0) };
        lblCand = new Label { Text = "Book 點位清單 (一個閥箱一行)", Location = new Point(6, 4), AutoSize = true, ForeColor = Ui.Teal, Font = new Font("Microsoft JhengHei UI", 9.5f, FontStyle.Bold) };
        btnCandDown = new RoundButton { Arrow = 2, Text = "", Size = new Size(26, 22), Enabled = false, Anchor = AnchorStyles.Top | AnchorStyles.Right };
        btnCandUp = new RoundButton { Arrow = 1, Text = "", Size = new Size(26, 22), Enabled = false, Anchor = AnchorStyles.Top | AnchorStyles.Right };
        btnCheckAll = new RoundButton { Text = "全選", Size = new Size(64, 22), Visible = false, Anchor = AnchorStyles.Top | AnchorStyles.Right };
        head.Resize += delegate { btnCheckAll.Location = new Point(head.Width - 72, 2); };
        btnCheckAll.Click += delegate
        {
            bool all = lvBook.Items.Count > 0;
            foreach (ListViewItem it0 in lvBook.Items) if (!it0.Checked) { all = false; break; }
            foreach (ListViewItem it0 in lvBook.Items) it0.Checked = !all;
        };
        head.Controls.Add(lblCand); head.Controls.Add(btnCheckAll);
        root.Controls.Add(head, 0, 5);

        // --- 第 5 列:Book 點位清單 ---
        lvBook = new ListView { View = View.Details, FullRowSelect = true, HideSelection = false, MultiSelect = false, Font = new Font("Microsoft JhengHei UI", 9.5f), OwnerDraw = false };
        string[] bc = { "[VMB][Submain]Code", "差值", "剩餘點位", "已用", "GAS Name", "VMB Area", "VMB SCADA Status" };
        foreach (string h in bc) lvBook.Columns.Add(h, 100);
        float[] bw = { 26, 7, 24, 8, 11, 12, 12 };
        EventHandler fit = delegate
        {
            int tot = Math.Max(200, lvBook.ClientSize.Width - SystemInformation.VerticalScrollBarWidth - 2);
            for (int i = 0; i < bw.Length && i < lvBook.Columns.Count; i++) lvBook.Columns[i].Width = (int)(tot * bw[i] / 100f);
        };
        lvBook.SizeChanged += fit;
        lvBook.SelectedIndexChanged += delegate
        {
            if (suppressBook || lvBook.SelectedItems.Count == 0) return;
            Group g = lvBook.SelectedItems[0].Tag as Group;
            if (g == null || g.Sticks.Count == 0) return;
            Cand c = g.Sticks[0];             // 預設選該閥箱剩餘的第一個 Stick
            suppressSelect = true;
            lbCand.SelectedIndex = -1;
            for (int i = 0; i < lbCand.Items.Count; i++)
                if (object.ReferenceEquals(lbCand.Items[i], g)) { lbCand.SelectedIndex = i; break; }
            SelectStick(c);
            suppressSelect = false;
            UpdatePipePreview();
            SetStatus(true, "已選 " + g.Code + ",VMBStick 預設為「" + (c.Stick.Length > 0 ? c.Stick : c.Code) + "」," + g.RemainText() + "。");
            Run(delegate { GoToStick(c); });
        };
        Control lvBox = RoundBox.Box(lvBook);
        lvBox.Dock = DockStyle.Fill; lvBox.Margin = new Padding(4, 0, 4, 4);
        root.Controls.Add(lvBox, 0, 6);

        // 舊的「最近 10 組閥箱」清單改成看不見的資料來源 (保留選取邏輯),畫面上由 Book 點位清單顯示
        lbCand = new ListBox { Visible = false };
        lbCand.SelectedIndexChanged += delegate
        {
            if (suppressSelect) return;
            Group g = lbCand.SelectedItem as Group;
            if (g == null || g.Sticks.Count == 0) return;
            Cand c = g.Sticks[0];   // 預設選該閥箱剩餘的第一個 Stick
            SelectStick(c);
            UpdatePipePreview();
            SelectBookRow(c);
            SetStatus(true, "已選 " + g.Code + ",VMBStick 預設為「" + (c.Stick.Length > 0 ? c.Stick : c.Code) + "」。");
            Run(delegate { GoToStick(c); });
        };
        p.Controls.Add(lbCand);
        IntPtr hh = lbCand.Handle;       // 先建立控制代碼,程式指定選取時才會觸發事件
        UpdatePipePreview();
    }

    // 清單:同一個閥箱只顯示一行 (差值、剩幾個點、已用幾個)
    bool toolMode;
    Dictionary<int, bool> codeRed; string codeRedKey = "";
    // Book 裡 VMB Code 欄每列是不是紅字 (依 Book 檔的字色;讀不到就都當黑字)
    bool IsRedCode(SheetData sd, int row)
    {
        try
        {
            string key = OfflineBook.Path + "|" + OfflineBook.Sheet + "|" + (System.IO.File.Exists(OfflineBook.Path) ? System.IO.File.GetLastWriteTimeUtc(OfflineBook.Path).Ticks : 0);
            if (codeRed == null || codeRedKey != key)
            {
                int cc = sd.Need("VMB Code");
                codeRed = BookStyle.RedRows(OfflineBook.Path, OfflineBook.Sheet, cc);
                codeRedKey = key;
            }
            bool r; return codeRed.TryGetValue(row, out r) && r;
        }
        catch (Exception) { codeRed = new Dictionary<int, bool>(); return false; }
    }
    static readonly string[] BookCols = { "[VMB][Submain]Code", "差值", "剩餘點位", "已用", "GAS Name", "VMB Area", "VMB SCADA Status" };
    static readonly string[] ToolCols = { "[VMB][Submain]Code-Stick", "Tool Chamber", "機台柱位", "Supply Status", "GAS Name", "VMB Area", "VMB SCADA Status" };
    class ToolRow { public int Row; public string Code = "", Stick = ""; }
    void SetBookMode(bool tool)
    {
        toolMode = tool;
        lvBook.CheckBoxes = tool;
        string[] h = tool ? ToolCols : BookCols;
        for (int i = 0; i < h.Length && i < lvBook.Columns.Count; i++) lvBook.Columns[i].Text = h[i];
        if (btnCheckAll != null) btnCheckAll.Visible = tool;
    }

    // 篩選機台碼:列出 Book 裡這個機台碼已填的所有列 (勾選後可一次清除填寫)
    void ShowToolRows()
    {
        string tool = fb[1].Text.Trim();
        if (tool.Length == 0) { SetStatus(false, "請先填入機台碼 (Source /Tool Code)。"); return; }
        SheetData sd = SheetData.Load(null);
        int cTool = sd.Need("Source /Tool Code"), cCode = sd.Need("VMB Code"), cStick = sd.FindStick(), cSup = sd.Need("Supply Status");
        int cCh, cPos, cGas, cArea, cScada;
        if (!sd.Find("Tool Chamber", out cCh)) cCh = 0;
        if (!sd.Find("機台柱位", out cPos)) cPos = 0;
        if (!sd.Find("GAS Name", out cGas)) cGas = 0;
        if (!sd.Find("VMB Area", out cArea)) cArea = 0;
        if (!sd.Find("VMB Scada Status", out cScada)) cScada = 0;
        suppressBook = true;
        SetBookMode(true);
        lvBook.BeginUpdate();
        lvBook.Items.Clear();
        int n = 0;
        for (int r = sd.HR + 1; r <= sd.LastRow; r++)
        {
            if (!string.Equals(sd.Cell(r, cTool).Trim(), tool, StringComparison.OrdinalIgnoreCase)) continue;
            ToolRow tr = new ToolRow { Row = r, Code = sd.Cell(r, cCode), Stick = sd.Cell(r, cStick) };
            ListViewItem it = new ListViewItem(tr.Stick.Length > 0 ? tr.Code + "-" + tr.Stick : tr.Code) { Tag = tr, UseItemStyleForSubItems = false };
            it.ForeColor = IsRedCode(sd, r) ? Color.FromArgb(0xC0, 0x00, 0x00) : Color.Black;
            it.SubItems.Add(cCh > 0 ? sd.Cell(r, cCh) : ""); it.SubItems.Add(cPos > 0 ? sd.Cell(r, cPos) : "");
            it.SubItems.Add(sd.Cell(r, cSup)); it.SubItems.Add(cGas > 0 ? sd.Cell(r, cGas) : "");
            it.SubItems.Add(cArea > 0 ? sd.Cell(r, cArea) : ""); it.SubItems.Add(cScada > 0 ? sd.Cell(r, cScada) : "");
            lvBook.Items.Add(it); n++;
        }
        lvBook.EndUpdate();
        suppressBook = false;
        lblCand.Text = "機台 " + tool + " 在 Book 的列:共 " + n + " 列 (勾選後按「清除填寫」一次清除)";
        if (n == 0) SetStatus(false, "Book 裡找不到機台碼「" + tool + "」的列。");
        else SetStatus(true, "機台碼「" + tool + "」共 " + n + " 列。勾選要清除的列,再按「清除填寫」。");
    }

    void FillBookList(List<Group> groups)
    {
        if (lvBook == null) return;
        if (toolMode) SetBookMode(false);
        SheetData sdL = null;
        try { sdL = SheetData.Load(null); } catch (Exception) { }
        suppressBook = true;
        lvBook.BeginUpdate();
        lvBook.Items.Clear();
        int n = 0;
        foreach (Group g in groups)
        {
            if (g.Sticks.Count == 0) continue;
            Cand c0 = g.Sticks[0];
            ListViewItem it = new ListViewItem(g.Code) { Tag = g, UseItemStyleForSubItems = false };
            it.ForeColor = IsRedCode(sdL, c0.Row) ? Color.FromArgb(0xC0, 0x00, 0x00) : Color.Black;      // 和 Book 一樣:黑字就黑字,紅字才紅
            it.SubItems.Add(g.Dist >= 0 ? "差" + g.Dist : "");
            it.SubItems.Add(g.RemainText());
            it.SubItems.Add(g.UsedText());
            it.SubItems.Add(c0.Gas); it.SubItems.Add(c0.Area); it.SubItems.Add(c0.Scada);
            lvBook.Items.Add(it);
            if (++n >= 3000) break;
        }
        lvBook.EndUpdate();
        suppressBook = false;
    }

    static List<Group> GroupsOf(List<Cand> rows)
    {
        List<Group> r = new List<Group>();
        foreach (Cand c in rows) if (c.Grp != null && !r.Contains(c.Grp)) r.Add(c.Grp);
        return r;
    }

    void SelectBookRow(Cand c)
    {
        if (lvBook == null) return;
        suppressBook = true;
        foreach (ListViewItem it in lvBook.Items)
            if (object.ReferenceEquals(it.Tag, c.Grp)) { it.Selected = true; it.EnsureVisible(); break; }
        suppressBook = false;
    }

    // 依「開Tee數量」重建每個 Tee 的 Tool Chamber 填寫格 (保留已填的內容)
    void RebuildTeeBoxes()
    {
        if (pnlTee == null) return;
        int n;
        if (!int.TryParse(numTee.Text.Trim(), out n)) n = 0;
        if (n < 0) n = 0;
        if (n > 12) n = 12;
        List<string> old = new List<string>();
        foreach (TextBox b0 in teeBoxes) old.Add(b0.Text);
        pnlTee.SuspendLayout();
        pnlTee.Controls.Clear();
        teeBoxes.Clear();
        for (int k = 0; k < n; k++)
        {
            TextBox tb = new TextBox { Size = new Size(100, 28), Text = k < old.Count ? old[k] : "" };
            SetCue(tb, "Tee " + (k + 1));
            Control bx = RoundBox.Box(tb); bx.Margin = new Padding(0, 0, 6, 0);
            pnlTee.Controls.Add(bx);
            teeBoxes.Add(tb);
        }
        pnlTee.ResumeLayout();
    }

    void UpdatePipePreview()
    {
        if (lblPipe == null || cbStick == null) return;
        string hdr = "管線長度欄 (指定的兩種標題)";
        Cand c = CurrentStick();
        if (!chkPipe.Checked) lblPipe.Text = "管線長度欄位不會填入。";
        else if (c == null) lblPipe.Text = "將填入 " + hdr + " (差值 + 12~16,取 4 的倍數)";
        else if (c.Dist < 0) lblPipe.Text = c.NoPos ? "此氣源點無法得知是幾柱,不計算長度差值,管線長度不會填入。" : "此列尚無差值 (請在篩選分頁輸入柱位並找最近點),管線長度不會填入。";
        else lblPipe.Text = "差值 " + c.Dist + " + " + (PipeLen(c.Dist) - c.Dist) + " = " + PipeLen(c.Dist) + " (4 的倍數),將填入 " + hdr;
    }

    void PopulateSupply(SheetData sd)
    {
        if (cbSupply != null) { cbSupply.Text = DefaultSupply; return; }     // Supply Status 固定寫入「預排」,不用再讀選單
        string prev = cbSupply.Text;
        int col = sd.Need("Supply Status");
        List<string> list = new List<string>();
        HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (int r = sd.HR + 1; r <= sd.LastRow; r++)
        {
            string t = sd.Cell(r, col);
            if (t.Length > 0 && seen.Add(t)) list.Add(t);
        }
        if (seen.Add(DefaultSupply)) list.Add(DefaultSupply);   // 確保「預排」一定在選單裡
        list.Sort(StringComparer.CurrentCultureIgnoreCase);
        cbSupply.Items.Clear();
        cbSupply.Items.Add(NoChange);
        foreach (string t in list) cbSupply.Items.Add(t);
        cbSupply.Text = (prev.Length > 0) ? prev : DefaultSupply;
    }

    // ===== 更新點位:把來源點位的填寫資料移到另一個點位 =====
    static readonly string[] MoveHeaders = {
        "DEPT", "Source /Tool Code", "Tool Chamber", "機台柱位", "Tool Pressure(kg/cm2)",
        "Tool Max Flow (LPM)", "EQ(K)", "承商排點日期", "排點廠商", "Supply Status", SheetData.PipeHeader, "ODD Date" };
    const int MvMach = 3, MvSupply = 9, MvPipe = 10;

    DropCard bookCard3, supplyCard;
    SupplyFile supplyFile;
    ListView lvSup;

    void BuildUpdateTab(TabPage p)
    {
        tbSupTools = new TextBox(); tbSupDate = new TextBox();      // 舊的「預排 → 供氣中」輸入欄不再顯示
        Font title = new Font("Microsoft JhengHei UI", 10.5f, FontStyle.Bold);
        Font small = new Font("Microsoft JhengHei UI", 8.5f);
        p.Padding = new Padding(10, 12, 10, 8);

        TableLayoutPanel root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 1, Margin = new Padding(0) };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        p.Controls.Add(root);

        // ===== 右:更新供氣機台 =====
        TableLayoutPanel R = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Margin = new Padding(0) };
        R.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        Label t2 = new Label { Text = "更新供氣機台", Dock = DockStyle.Fill, ForeColor = Ui.Teal, Font = title, TextAlign = ContentAlignment.MiddleLeft, Margin = new Padding(0) };
        R.RowStyles.Add(new RowStyle(SizeType.Absolute, 30)); R.Controls.Add(t2, 0, 0);

        TableLayoutPanel cards = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = new Padding(0) };
        cards.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); cards.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        bookCard3 = new DropCard { Dock = DockStyle.Fill, Margin = new Padding(0, 0, 5, 0), Title = "拖入 Book xlsx", Hint = "TAKE OFF BOOK", Badge = "BOOK", DoneHint = "已讀取,可再拖入更換" };
        bookCard3.Click += delegate { Run(delegate { ImportBook(null); }); };
        supplyCard = new DropCard { Dock = DockStyle.Fill, Margin = new Padding(5, 0, 0, 0), Title = "拖入已供氣機台 xlsx", Hint = "GD大表", Badge = "XLS", DoneHint = "已讀取,可再拖入更換" };
        supplyCard.Click += delegate { Run(delegate { ImportSupply(null); }); };
        cards.Controls.Add(bookCard3, 0, 0); cards.Controls.Add(supplyCard, 1, 0);
        R.RowStyles.Add(new RowStyle(SizeType.Absolute, 72)); R.Controls.Add(cards, 0, 1);

        lvSup = new ListView { Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true, HideSelection = false, Font = new Font("Microsoft JhengHei UI", 9f), Margin = new Padding(0, 8, 0, 8), BorderStyle = BorderStyle.FixedSingle };
        lvSup.Columns.Add("機台", 150); lvSup.Columns.Add("氣體", 150); lvSup.Columns.Add("已供氣", 110); lvSup.Columns.Add("Book 狀態", 110); lvSup.Columns.Add("動作", 200);
        lvSup.Resize += delegate
        {
            int fixedW = lvSup.Columns[0].Width + lvSup.Columns[1].Width + lvSup.Columns[2].Width + lvSup.Columns[3].Width;
            lvSup.Columns[4].Width = Math.Max(160, lvSup.ClientSize.Width - fixedW - 2);
        };
        R.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); R.Controls.Add(lvSup, 0, 2);

        FlowLayoutPanel bar = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = true, Margin = new Padding(0) };
        Button upd = new RoundButton { Text = "更新已供氣機台", Size = new Size(128, 34), Margin = new Padding(0, 0, 8, 6) };
        upd.Click += delegate { Run(UpdateSupplyFile); };
        Button rel = new RoundButton { Text = "重新載入已供氣.xlsx", Size = new Size(148, 34), Margin = new Padding(0, 0, 8, 6) };
        rel.Click += delegate { Run(ReloadSupply); };
        Button flt = new RoundButton { Text = "篩選供氣機台", Size = new Size(108, 34), Margin = new Padding(0, 0, 8, 6) };
        flt.Click += delegate { Run(FilterSupplyTools); };
        Button pink = new RoundButton { Text = "預排 → 供氣中", Size = new Size(120, 34), Margin = new Padding(0, 0, 8, 6), Primary = true };
        pink.Click += delegate { Run(SupplyToBook); };
        Button clr = new RoundButton { Text = "清除篩選", Size = new Size(88, 34), Margin = new Padding(0, 0, 8, 6) };
        clr.Click += delegate { Run(ClearFilter); };
        Button img2 = new RoundButton { Text = "輸出圖片", Size = new Size(88, 34), Margin = new Padding(0, 0, 8, 6) };
        img2.Click += delegate { Run(delegate { ExportBookPicture("supply"); }); };
        bar.Controls.Add(upd); bar.Controls.Add(rel); bar.Controls.Add(flt); bar.Controls.Add(pink); bar.Controls.Add(clr); bar.Controls.Add(img2);
        R.RowStyles.Add(new RowStyle(SizeType.Absolute, 82)); R.Controls.Add(bar, 0, 3);
        RichHint rh = new RichHint { Dock = DockStyle.Fill, Margin = new Padding(0), Text = "提醒: 請{打開}book檔  請{關閉}已供氣機台" };
        R.RowStyles.Add(new RowStyle(SizeType.Absolute, 22)); R.Controls.Add(rh, 0, 4); R.RowCount = 5;
        root.Controls.Add(R, 0, 0);
    }

    // ---- 已供氣機台:讀檔 / 比對 / 更新 ----
    class BookEnt { public string Tool = "", Gas = "", Supply = "", SupDate = ""; public int Row; }
    class SupCmp { public SupRow S; public BookEnt B; public string Tool = "", Gas = "", FileTxt = "", Action = "", Kind = ""; public DateTime? Date; }

    void ImportSupply(string path)
    {
        if (path == null)
        {
            using (OpenFileDialog dlg = new OpenFileDialog { Filter = "已供氣機台 (*.xlsx;*.xlsm)|*.xlsx;*.xlsm", Title = "選擇已供氣機台 xlsx" })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                path = dlg.FileName;
            }
        }
        SupplyFile f;
        try { f = SupplyFile.Load(path); }
        catch (Exception ex) { SetStatus(false, "讀取已供氣機台失敗:" + ex.Message); return; }
        supplyFile = f;
        supplyCard.FileName = f.FileName; supplyCard.Invalidate();
        tabs.SelectedIndex = 2;
        RunSupplyCompare();
    }

    void ReloadSupply()
    {
        if (supplyFile == null) { SetStatus(false, "請先拖入已供氣機台 xlsx。"); return; }
        SupplyFile f;
        try { f = SupplyFile.Load(supplyFile.Path); }
        catch (Exception ex) { SetStatus(false, "重新載入失敗:" + ex.Message); return; }
        supplyFile = f;
        RunSupplyCompare();
    }

    // Book 的 (機台, 氣體, 狀態, 供氣日期):優先讀 Excel 目前開著的 Book;沒有 Excel 就用拖入的 Book 檔 (只能比對、不能寫入)
    List<BookEnt> BookEntries(out SheetData sdOut) { return BookEntries(out sdOut, false); }

    // needExcel = false:有拖入 Book 檔就用那份檔 (比對、更新已供氣機台用,不碰 Excel);needExcel = true:一定讀 Excel 目前開著的 Book (要寫入時用)
    List<BookEnt> BookEntries(out SheetData sdOut, bool needExcel)
    {
        sdOut = null;
        List<BookEnt> l = new List<BookEnt>();
        if (!needExcel && bookFile != null) return BookFileEntries();
        try
        {
            SheetData sd = SheetData.Load(null);
            int cT, cG, cS;
            if (sd.Find("Source /Tool Code", out cT) && sd.Find("GAS Name", out cG) && sd.Find("Supply Status", out cS))
            {
                int cD; if (!sd.Find("Supply Date", out cD)) cD = 0;
                for (int r = sd.HR + 1; r <= sd.LastRow; r++)
                {
                    string t = Sq(sd.Cell(r, cT)); if (t.Length == 0) continue;
                    BookEnt e = new BookEnt(); e.Tool = t; e.Gas = Sq(sd.Cell(r, cG)); e.Supply = Sq(sd.Cell(r, cS)); e.Row = r;
                    e.SupDate = cD > 0 ? XlDate(sd.Cell(r, cD)) : "";
                    l.Add(e);
                }
                sdOut = sd;
                return l;
            }
        }
        catch (Exception) { }
        if (needExcel) throw new Exception("找不到 Excel 裡的 Book (需要標題列有 Source /Tool Code、GAS Name、Supply Status),請先用 Excel 開啟 Book。");
        throw new Exception("請先拖入 Book xlsx,或用 Excel 開啟 Book。");
    }

    List<BookEnt> BookFileEntries()
    {
        List<BookEnt> l = new List<BookEnt>();
        foreach (BookRow br in bookFile.Rows)
        {
            if (br.Tool.Trim().Length == 0) continue;
            BookEnt e = new BookEnt(); e.Tool = Sq(br.Tool); e.Gas = Sq(br.Gas); e.Supply = Sq(br.Supply); e.Row = br.Row; e.SupDate = XlDate(br.SupDate);
            l.Add(e);
        }
        return l;
    }

    // Book 的種類 → 機台碼第六位的限制:A1A2:1~6 (1、2 = A1 3F;3 = 5F;4、5 = A2 3F;6 = 5F);A3:L (3F)、M (5F);A3-2:P (3F)、Q (5F)
    static string BookFamily(string name)
    {
        name = name ?? "";
        if (name.IndexOf("A3-2", StringComparison.OrdinalIgnoreCase) >= 0) return "A3-2";
        if (Regex.IsMatch(name, @"A1\s*-?\s*A2", RegexOptions.IgnoreCase)) return "A1A2";
        if (Regex.IsMatch(name, @"(^|[^A-Za-z0-9])A3(?![-\d])", RegexOptions.IgnoreCase)) return "A3";
        return "";
    }
    static string FamLetters(string fam) { return fam == "A1A2" ? "123456" : fam == "A3" ? "LM" : fam == "A3-2" ? "PQ" : ""; }
    public static bool ToolInFamilyPub(string t, string f) { return ToolInFamily(t, f); }
    static bool ToolInFamily(string tool, string fam)
    {
        string L = FamLetters(fam);
        if (L.Length == 0) return true;
        string t = Regex.Replace(tool ?? "", @"\s", "");
        return t.Length >= 6 && L.IndexOf(char.ToUpperInvariant(t[5])) >= 0;
    }
    string SupplyBookFamily(SheetData sd)
    {
        string n = bookFile != null ? bookFile.FileName : (sd != null ? sd.BookName : "");
        string f = BookFamily(n);
        if (f.Length == 0 && sd != null) f = BookFamily(sd.BookName);
        return f;
    }

    List<SupCmp> BuildSupplyCompare(List<BookEnt> book, string fam)
    {
        List<SupCmp> res = new List<SupCmp>();
        Dictionary<string, List<BookEnt>> byTool = new Dictionary<string, List<BookEnt>>();
        foreach (BookEnt e in book) { string k = K(e.Tool); if (!byTool.ContainsKey(k)) byTool[k] = new List<BookEnt>(); byTool[k].Add(e); }
        foreach (string tool in supplyFile.Tools())
        {
            if (!ToolInFamily(tool, fam)) continue;       // 這份 Book 只比對機台碼第六位符合的機台
            List<BookEnt> es;
            if (!byTool.TryGetValue(K(tool), out es))
            { SupCmp c0 = new SupCmp(); c0.Tool = tool; c0.Gas = "-"; c0.Action = "Book 沒有這台"; c0.Kind = "skip"; res.Add(c0); continue; }
            foreach (BookEnt e in es)
            {
                SupCmp c = new SupCmp(); c.B = e; c.Tool = tool; c.Gas = e.Gas;
                SupRow r = supplyFile.Resolve(tool, e.Gas); c.S = r;
                if (r == null) { c.FileTxt = "-"; c.Action = "檔案沒列這個氣體"; c.Kind = "skip"; }
                else if (!r.Status.Equals("Y", StringComparison.OrdinalIgnoreCase)) { c.FileTxt = "N"; c.Action = "尚未供氣 (N)"; c.Kind = "skip"; }
                else
                {
                    c.Date = r.Date;
                    c.FileTxt = r.Date.HasValue ? r.Date.Value.ToString("yyyy/MM/dd") : "Y";
                    if (Eq(e.Supply, "預排")) { c.Action = "→ 供氣中" + (r.Date.HasValue ? " " + r.Date.Value.ToString("MM/dd") : ""); c.Kind = "set"; }
                    else if (Eq(e.Supply, "供氣中"))
                    {
                        if (e.SupDate.Length == 0 && r.Date.HasValue) { c.Action = "補供氣日期"; c.Kind = "date"; }
                        else { c.Action = "已是供氣中"; c.Kind = "ok"; }
                    }
                    else { c.Action = "Book 狀態「" + (e.Supply.Length > 0 ? e.Supply : "空") + "」不改"; c.Kind = "skip"; }
                }
                res.Add(c);
            }
        }
        return res;
    }

    void RunSupplyCompare()
    {
        lvSup.Items.Clear();
        if (supplyFile == null) { SetStatus(false, "請先拖入已供氣機台 xlsx。"); return; }
        SheetData sd; List<BookEnt> book;
        try { book = BookEntries(out sd); }
        catch (Exception ex) { SetStatus(true, "已讀取已供氣機台 " + supplyFile.Tools().Count + " 台。" + ex.Message + " 才能比對。"); return; }
        string fam = SupplyBookFamily(sd);
        List<SupCmp> cmpL = BuildSupplyCompare(book, fam);
        int set = 0, dat = 0, ok = 0, noBook = 0, skip = 0;
        lvSup.BeginUpdate();
        foreach (SupCmp c in cmpL)
        {
            ListViewItem it = new ListViewItem(c.Tool);
            it.SubItems.Add(c.Gas); it.SubItems.Add(c.FileTxt); it.SubItems.Add(c.B == null ? "" : (c.B.Supply.Length > 0 ? c.B.Supply : "空")); it.SubItems.Add(c.Action);
            if (c.Kind == "set" || c.Kind == "date") it.ForeColor = Color.FromArgb(33, 115, 70);
            else if (c.Kind == "ok") it.ForeColor = Color.Gray;
            else it.ForeColor = Color.FromArgb(190, 110, 20);
            if (c.Kind == "set") set++; else if (c.Kind == "date") dat++; else if (c.Kind == "ok") ok++; else if (c.B == null) noBook++; else skip++;
            lvSup.Items.Add(it);
        }
        lvSup.EndUpdate();
        int inFam = 0; foreach (string t in supplyFile.Tools()) if (ToolInFamily(t, fam)) inFam++;
        SetStatus(true, (fam.Length > 0 ? fam + " Book,只比對機台碼第六位為「" + FamLetters(fam) + "」的機台 " + inFam + " 台 (檔案共 " + supplyFile.Tools().Count + " 台)" : "無法由檔名判斷 A1A2 / A3 / A3-2,比對全部 " + supplyFile.Tools().Count + " 台") + ";Book 來源:" + (bookFile != null ? "拖入的 " + bookFile.FileName : "Excel" + (sd != null && sd.BookName.Length > 0 ? " (" + sd.BookName + ")" : ""))
            + "。可改成供氣中 " + set + " 列、補日期 " + dat + " 列、已是供氣中 " + ok + " 列、不改 " + skip + " 列、Book 沒有的機台 " + noBook + " 台。");
    }

    // 左:在 Excel 的 Book 篩選出「已供氣機台」檔案裡的機台 (只含符合這份 Book 種類的機台)
    void FilterSupplyTools()
    {
        if (supplyFile == null) { SetStatus(false, "請先拖入已供氣機台 xlsx。"); return; }
        SheetData sd; List<BookEnt> book = BookEntries(out sd, true);
        if (bookFile != null && sd.BookName.Length > 0 && !string.Equals(sd.BookName, bookFile.FileName, StringComparison.OrdinalIgnoreCase))
        { SetStatus(false, "Excel 目前的活頁簿是「" + sd.BookName + "」,和拖入的 Book「" + bookFile.FileName + "」不同。請在 Excel 切到拖入的那份 Book 再按一次。"); return; }
        string fam = SupplyBookFamily(sd);
        HashSet<string> want = new HashSet<string>();
        foreach (string t in supplyFile.Tools()) if (ToolInFamily(t, fam)) want.Add(K(t));
        List<string> vals = new List<string>(); HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (BookEnt e in book) if (want.Contains(K(e.Tool)) && seen.Add(e.Tool)) vals.Add(e.Tool);
        if (vals.Count == 0) { SetStatus(false, "Book 裡找不到已供氣機台檔內的機台" + (fam.Length > 0 ? " (只看機台碼第六位為「" + FamLetters(fam) + "」的機台)" : "") + "。"); return; }
        SetStatus(true, "Book 裡有已供氣機台檔內的已供氣機台檔內的 " + vals.Count + " 台機台" + (fam.Length > 0 ? " (" + fam + ",機台碼第六位「" + FamLetters(fam) + "」)" : "") + "。要看全部請按「清除篩選」。");
    }

    // 橘:依 Book 的 GAS Name,把已供氣機台檔裡「整台 (氣體空白)」與「其他氣體」展開成明確的氣體列 (覆蓋原檔)
    void UpdateSupplyFile()
    {
        if (supplyFile == null) { SetStatus(false, "請先拖入已供氣機台 xlsx。"); return; }
        SheetData sd; List<BookEnt> book = BookEntries(out sd);       // 只讀 Book,不改 Book
        string famU = SupplyBookFamily(sd);
        Dictionary<string, List<string>> bg = new Dictionary<string, List<string>>();
        foreach (BookEnt e in book)
        {
            if (e.Gas.Length == 0 || !ToolInFamily(e.Tool, famU)) continue;
            string k = K(e.Tool); List<string> l;
            if (!bg.TryGetValue(k, out l)) { l = new List<string>(); bg[k] = l; }
            if (!l.Contains(e.Gas)) l.Add(e.Gas);
        }
        SupplyFile f = SupplyFile.Load(supplyFile.Path);      // 重新讀,避免用到舊內容
        supplyFile = f;
        List<SupExpand> plan = f.PlanExpand(bg);
        int added = 0; foreach (SupExpand e in plan) added += e.Gases.Count - 1;
        // 比對 Book 後,「book更新狀態」填 Y:該列對到的氣體在 Book 都已是供氣中 (展開後的列號會變,所以展開存檔後再比對一次)
        StringBuilder sb = new StringBuilder();
        sb.AppendLine("只會修改已供氣機台檔「" + f.FileName + "」,不會動 Book。");
        sb.AppendLine();
        if (plan.Count > 0)
        {
            sb.AppendLine("1. 依 Book 的 GAS Name,展開 " + plan.Count + " 列 (共增加 " + added + " 列):");
            int shown = 0;
            foreach (SupExpand e in plan)
            {
                if (shown++ >= 10) { sb.AppendLine("   …還有 " + (plan.Count - 10) + " 筆"); break; }
                sb.AppendLine("   " + e.Row.Tool + "「" + (e.Row.Gas.Length > 0 ? e.Row.Gas : "(空白=整台)") + "」→ " + string.Join("、", e.Gases.ToArray()));
            }
            sb.AppendLine("   (每個新列沿用原列的送氣狀態、送氣時間)");
        }
        else sb.AppendLine("1. 沒有需要展開的列。");
        sb.AppendLine("2. 依機台碼第六位分區 (A1 / A2 / A3 / A3-2) 並同樓層排在一起,每區最上方加一列「【區域】」橫列。");
        sb.AppendLine("(「book更新狀態」不會更動;那一欄由「預排 → 供氣中」填。)");
        sb.AppendLine();
        sb.AppendLine("會直接覆蓋原檔 (不留備份),確定?");
        if (MessageBox.Show(this, sb.ToString(), "更新已供氣機台", MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK) { SetStatus(true, "已取消。"); return; }
        try
        {
            f.SaveExpand(plan); f = SupplyFile.Load(f.Path); supplyFile = f;       // 展開氣體 + 分區排序
            supplyFile = SupplyFile.Load(f.Path);
            RunSupplyCompare();
            SetStatus(true, "已更新「" + f.FileName + "」:展開 " + plan.Count + " 列 (增加 " + added + " 列)、依區域/樓層重新排序。「book更新狀態」和 Book 都沒有動。");
        }
        catch (System.IO.IOException ex) { SetStatus(false, "寫入失敗,檔案可能在 Excel 開著,請先關閉再試:" + ex.Message); }
    }

    // 粉:依已供氣機台,把 Book 的 Supply Status 預排 → 供氣中,並填入供氣日期
    void SupplyToBook()
    {
        if (supplyFile == null) { SetStatus(false, "請先拖入已供氣機台 xlsx。"); return; }
        SheetData sd; List<BookEnt> book = BookEntries(out sd, true);      // 直接讀 Book 檔
        if (bookFile != null && sd.BookName.Length > 0 && !string.Equals(sd.BookName, bookFile.FileName, StringComparison.OrdinalIgnoreCase))
        { SetStatus(false, "Excel 目前的活頁簿是「" + sd.BookName + "」,和拖入的 Book「" + bookFile.FileName + "」不同,沒有寫入。請在 Excel 切到拖入的那份 Book 再按一次。"); return; }
        string famLock = SupplyBookFamily(sd);
        if (famLock == "A3" || famLock == "A3-2") { SetStatus(false, "A3 / A3-2 的 Book 暫時鎖定,不能用「預排 → 供氣中」改 Book (目前只開放 A1A2)。"); return; }
        List<SupCmp> cmpL = BuildSupplyCompare(book, famLock);
        List<SupCmp> todo = new List<SupCmp>();
        int set = 0, dat = 0;
        foreach (SupCmp c in cmpL) if (c.Kind == "set" || c.Kind == "date") { todo.Add(c); if (c.Kind == "set") set++; else dat++; }
        int cSup = sd.Need("Supply Status"), cDate = 0;
        bool hasDate = sd.Find("Supply Date", out cDate);
        StringBuilder sb = new StringBuilder();
        if (bookFile != null && sd.BookName.Length > 0 && !string.Equals(sd.BookName, bookFile.FileName, StringComparison.OrdinalIgnoreCase))
            sb.AppendLine("注意:Excel 目前的活頁簿是「" + sd.BookName + "」,和拖入的 Book「" + bookFile.FileName + "」不同,會改 Excel 目前這份。\n");
        if (todo.Count == 0) sb.AppendLine("Excel Book「" + sd.BookName + "」沒有需要改的列 (已經是供氣中,或沒有對應的氣體)。");
        else sb.AppendLine("將在 Excel「" + sd.BookName + "」改 " + set + " 列的 Supply Status:預排 → 供氣中" + (dat > 0 ? ",另補 " + dat + " 列的供氣日期" : "") + (hasDate ? "(填入已供氣機台的送氣時間)。" : "(Book 找不到 Supply Date 欄,不填日期)。"));
        sb.AppendLine();
        int shown = 0;
        foreach (SupCmp c in todo) { if (shown++ >= 10) { sb.AppendLine("…還有 " + (todo.Count - 10) + " 列"); break; } sb.AppendLine(c.Tool + " " + c.Gas + "  " + c.Action); }
        sb.AppendLine(); sb.AppendLine("同時會更新已供氣機台檔「" + supplyFile.FileName + "」的「book更新狀態」:有日期的對應列填 Y,Book 沒有的機台標「book無」。"); sb.AppendLine("此動作無法復原,建議先備份。是否繼續?");
        // Book 沒有要改的列時,直接更新已供氣機台檔的「book更新狀態」,不再詢問
        if (todo.Count > 0 && MessageBox.Show(this, sb.ToString(), "預排 → 供氣中", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) { SetStatus(false, "已取消。"); return; }
        foreach (SupCmp c in todo)
        {
            if (c.Kind == "set") WriteText(c.B.Row, cSup, "供氣中");
            if (hasDate && c.Date.HasValue) WriteText(c.B.Row, cDate, c.Date.Value.ToString("yyyy/MM/dd"));
        }
        if (todo.Count > 0 && CommitBook().Length > 0) return;
        // 已供氣機台檔裡有日期的對應列,「book更新狀態」填 Y (和 Book 同時更新)
        List<int> mark = new List<int>();
        foreach (SupCmp c in cmpL) if (c.S != null && c.S.Date.HasValue && (c.Kind == "set" || c.Kind == "date" || c.Kind == "ok") && !mark.Contains(c.S.Row)) mark.Add(c.S.Row);
        string markMsg = "";
        Dictionary<int, string> marks = new Dictionary<int, string>();
        foreach (int r in mark) marks[r] = "Y";
        string famP = SupplyBookFamily(sd);
        HashSet<string> noBook = new HashSet<string>();
        foreach (SupCmp c in cmpL) if (c.B == null && c.Gas == "-") noBook.Add(K(c.Tool));
        int nNo = 0;
        foreach (SupRow r in supplyFile.Rows)
        {
            if (!ToolInFamily(r.Tool, famP)) continue;
            if (noBook.Contains(K(r.Tool))) { if (r.BookState != "book無") marks[r.Row] = "book無"; nNo++; }
            else if (r.BookState == "book無" && !marks.ContainsKey(r.Row)) marks[r.Row] = "";      // Book 後來有了,清掉舊的「book無」
        }
        if (marks.Count == 0 && todo.Count == 0) { SetStatus(true, "沒有需要改的列:Book 已是供氣中,已供氣機台檔的「book更新狀態」也沒有要更新的列。"); return; }
        if (marks.Count > 0)
        {
            try { supplyFile.MarkStatus(marks); supplyFile = SupplyFile.Load(supplyFile.Path); markMsg = ";已供氣機台檔「book更新狀態」填 Y " + mark.Count + " 列、Book 沒有的機台標「book無」"; }
            catch (System.IO.IOException ex) { markMsg = ";但「" + supplyFile.FileName + "」寫不進去 (可能在 Excel 開著,關閉後再按一次):" + ex.Message; }
        }
        RunSupplyCompare();
        SetStatus(true, (todo.Count == 0 ? "Excel Book 沒有要改的列" : "已改 Excel Book:" + set + " 列 Supply Status 預排 → 供氣中") + (todo.Count > 0 && hasDate ? ",供氣日期已填入" : "") + (dat > 0 ? ",補日期 " + dat + " 列" : "") + markMsg + "。");
    }

    static string Info(RowItem r)
    {
        if (r == null) return "";
        return "機台:" + r.Tool + "   柱位:" + r.Mach + "   狀態:" + r.Supply;
    }

    void UpdateInfos()
    {
        if (scSrc == null || scTgt == null || lblSrcInfo == null || lblTgtInfo == null) return;
        lblSrcInfo.Text = Info(scSrc.Selected);
        lblTgtInfo.Text = Info(scTgt.Selected);
    }

    void LoadUpdateRows()
    {
        SheetData sd = SheetData.Load(null);
        updKey = SheetData.SheetKey();
        int cCode = sd.Need("VMB Code"), cStick = sd.FindStick(), cTool = sd.Need("Source /Tool Code");
        int cMach = sd.Need("機台柱位"), cSup = sd.Need("Supply Status"), cDept = sd.Need("DEPT");
        List<RowItem> list = new List<RowItem>();
        for (int r = sd.HR + 1; r <= sd.LastRow; r++)
        {
            string code = sd.Cell(r, cCode);
            if (code.Length == 0) continue;
            RowItem it = new RowItem();
            it.Row = r; it.Code = code; it.Stick = sd.Cell(r, cStick);
            it.Tool = sd.Cell(r, cTool); it.Mach = sd.Cell(r, cMach);
            it.Supply = sd.Cell(r, cSup); it.Dept = sd.Cell(r, cDept);
            list.Add(it);
        }
        List<RowItem> listTgt = new List<RowItem>();
        foreach (RowItem it2 in list) if (!IsForbiddenStick(it2.Stick)) listTgt.Add(it2);      // 目標不列出禁用的 Stick
        scSrc.SetItems(list);
        scTgt.SetItems(listTgt);
        UpdateInfos();
        SetStatus(true, "已讀取 " + list.Count + " 個點位。可在來源、目標欄位直接打字篩選。");
    }

    void RunMove()
    {
        RowItem s = scSrc.Selected, t = scTgt.Selected;
        if (s == null || t == null) { SetStatus(false, "請從清單選擇(或完整輸入)來源與目標的 VMB Code-VMBStick。"); return; }
        if (s.Row == t.Row) { SetStatus(false, "來源和目標是同一個點位。"); return; }
        if (IsForbiddenStick(t.Stick)) { SetStatus(false, "目標的 VMBStick「" + t.Stick + "」禁止使用 (VE、V0、V1)。"); return; }

        SheetData sd = SheetData.Load(null);
        int cCode = sd.Need("VMB Code"), cStick = sd.FindStick();
        foreach (RowItem x in new RowItem[] { s, t })
        {
            if (x.Row <= sd.HR || x.Row > sd.LastRow || sd.Cell(x.Row, cCode) != x.Code || sd.Cell(x.Row, cStick) != x.Stick)
            { SetStatus(false, "資料列已變動,請按「重新讀取清單」後再選一次。"); return; }
        }

        List<string> hdrs = new List<string>(MoveHeaders);
        int odd;
        if (!sd.Find("ODD Date", out odd)) hdrs.Remove("ODD Date");     // 這個工作表沒有 ODD Date 欄就略過
        for (int k = 1; k < sd.PipeCols.Count; k++) hdrs.Add(SheetData.PipeHeader + "#" + k);   // 其他的管線長度欄
        int n = hdrs.Count;
        int[] cols = new int[n];
        for (int i = 0; i < n; i++) cols[i] = sd.ColOf(hdrs[i]);

        object[] sv = new object[n];
        for (int i = 0; i < n; i++) sv[i] = sd.V[s.Row - sd.R0, cols[i] - sd.C0];

        // 管線長度:依新點位與機台柱位重新計算 (差值 + 12~16,取 4 的倍數)
        string pipeNote = "";
        if (chkRecalc.Checked && SheetData.Txt(sv[MvPipe]).Length > 0)
        {
            int pn, dd; char pl; bool sg;
            if (ParsePos(SheetData.Txt(sv[MvMach]), out pn, out pl) && CodeDist(t.Code, pn, pl, true, out dd, out sg))
            {
                for (int i = 0; i < n; i++)
                    if (hdrs[i].StartsWith(SheetData.PipeHeader)) sv[i] = (double)PipeLen(dd);
            }
            else
                pipeNote = "(無法重新計算管線長度,已照原值移動)";
        }

        StringBuilder warn = new StringBuilder();
        for (int i = 0; i < n; i++)
        {
            string tText = sd.Cell(t.Row, cols[i]);
            string sText = SheetData.Txt(sv[i]);
            if (i == MvSupply)
            { if (!IsEmptySupply(tText)) warn.AppendLine("目標的 Supply Status 目前是「" + tText + "」,不是「空」。"); }
            else if (tText.Length > 0 && tText != sText)
                warn.AppendLine(SheetData.ShowName(hdrs[i]) + " 目前已有內容:" + tText + " → 將改為 " + (sText.Length > 0 ? sText : "(清空)"));
        }

        string msg = "要把\n  " + s.Key + "\n的資料移到\n  " + t.Key + "\n嗎?\n\n來源會被清空,Supply Status 改回「空」。";
        if (warn.Length > 0) msg += "\n\n注意:\n" + warn.ToString();
        if (MessageBox.Show(this, msg, "確認移動", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
        { SetStatus(false, "已取消。"); return; }

        // 寫入目標 / 清空來源 (直接改 Book 檔)
        for (int i = 0; i < n; i++)
        {
            object v = sv[i];
            string vs = v as string;
            if (v == null || (vs != null && vs.Length == 0)) BookDoc.Clear(t.Row, cols[i]);
            else BookDoc.Set(t.Row, cols[i], v);
        }
        for (int i = 0; i < n; i++)
        {
            if (i == MvSupply) BookDoc.Set(s.Row, cols[i], "空");
            else BookDoc.Clear(s.Row, cols[i]);
        }
        if (CommitBook().Length > 0) return;
        LoadUpdateRows();
        SetStatus(true, "已把 " + s.Key + " 移到 " + t.Key + "。" + pipeNote);
    }

    // ===== 單線圖 =====
    void BuildPdfTab(TabPage p)
    {
        pdfCard = new DropCard { Location = new Point(10, 10), Size = new Size(382, 72) };
        pdfCard.Click += delegate { Run(delegate { ImportPdf(null); }); };
        p.Controls.Add(pdfCard);
        lblPdfInfo = new Label { Location = new Point(12, 88), Size = new Size(378, 82), ForeColor = Color.DimGray, Font = new Font("Microsoft JhengHei UI", 8.5f), Text = "尚未匯入單線圖。" };
        p.Controls.Add(lblPdfInfo);
        lvPdf = new ListView { Location = new Point(12, 172), Size = new Size(378, 190), View = View.Details, FullRowSelect = true, GridLines = true, HideSelection = false };
        lvPdf.Columns.Add("氣體", 50); lvPdf.Columns.Add("管徑", 42); lvPdf.Columns.Add("氣源點", 112);
        lvPdf.Columns.Add("壓力/流量", 80); lvPdf.Columns.Add("機台點", 62);
        p.Controls.Add(lvPdf);
        RoundButton clr = new RoundButton { Text = "清除單線圖", Location = new Point(12, 368), Size = new Size(120, 30) };
        clr.Click += delegate { Run(ClearPdf); };
        p.Controls.Add(clr);
        p.Controls.Add(new Label
        {
            Text = "可直接把 TUMs xlsx 拖進這個視窗匯入 (用 SG、LDS 分頁辨識氣體)。匯入後會自動:\n1. EQ Name 填入「自動填寫」的 Source /Tool Code,MiCAP ODD 填入 ODD Date。\n2. 「篩選」頁的 VMB Area 預設為「Location/Floor」(可手動改選),並自動篩選 Supply Status 為空。\n3. GAS Name 只能選 TUMs 上有的氣體。\n4. 選好氣體後,「自動填寫」會帶入壓力 (Max/Min 取大,kg/cm2)、流量 (Peak/Min 取大,LPM);同一個 Take_Off_No 的多個 Tool Chamber 合併成 CH-A,B,C。",
            Location = new Point(12, 404), Size = new Size(378, 118), ForeColor = Color.DimGray, Font = new Font("Microsoft JhengHei UI", 8.5f)
        });
    }

    // 拖放檔案:使用 WinForms 內建的拖放 (不呼叫系統底層函式)
    void EnableDrop(Control c)
    {
        foreach (Control ch in c.Controls)
        {
            if (!dropSeen.Contains(ch))
            {
                dropSeen.Add(ch);
                ch.AllowDrop = true;
                ch.DragEnter += OnFileDragEnter;
                ch.DragDrop += OnFileDragDrop;
            }
            EnableDrop(ch);
        }
    }
    HashSet<Control> dropSeen = new HashSet<Control>();
    void AcceptDropOn(Control c) { EnableDrop(c); }

    void OnFileDragEnter(object sender, DragEventArgs e)
    { e.Effect = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None; }

    void OnFileDragDrop(object sender, DragEventArgs e)
    {
        string[] dropped = e.Data.GetData(DataFormats.FileDrop) as string[];
        List<string> files = new List<string>();
        if (dropped != null)
            foreach (string fn in dropped)
                if (fn.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) || fn.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) || fn.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase)) files.Add(fn);
        if (files.Count == 0) { SetStatus(false, "請拖入 TUMs xlsx (單線圖)、Book 或其他 xlsx。"); return; }
        BeginInvoke(new MethodInvoker(delegate
        {
            foreach (string ff in files)
            {
                string f2 = ff;
                if (f2.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)) Run(delegate { ImportPdf(f2); });
                else Run(delegate { ImportXlsx(f2); });
            }
        }));
    }

    // 所有單行輸入框 (文字框、下拉、多選) 高度一致,以下拉選單的實際高度為準
    void UniformHeights()
    {
        int h = cbScada.Height;
        RoundBox.BoxH = h;
        foreach (TabPage tp in tabs.TabPages) UniformIn(tp, h);
    }
    void UniformIn(Control parent, int h)
    {
        foreach (Control c in parent.Controls)
        {
            RoundBox rb = c as RoundBox;
            if (rb != null) rb.Relayout(h);
            else if (c is MultiCombo) c.Height = h;
            else if (c is Panel) UniformIn(c, h);
        }
    }

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        try { UniformHeights(); } catch (Exception) { }
        AllowDrop = true; DragEnter += OnFileDragEnter; DragDrop += OnFileDragDrop;
        try { EnableDrop(this); } catch (Exception) { }
        tabs.SelectedIndexChanged += delegate { try { EnableDrop(this); } catch (Exception) { } };
    }

    string pdfPath;
    void ImportPdf(string path)
    {
        if (path == null)
        {
            using (OpenFileDialog dlg = new OpenFileDialog { Filter = "TUMs xlsx 或單線圖 PDF (*.xlsx;*.xlsm;*.pdf)|*.xlsx;*.xlsm;*.pdf", Title = "選擇 TUMs xlsx (或單線圖 PDF)" })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                path = dlg.FileName;
            }
        }
        PdfDrawing d;
        try
        {
            if (path.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)) d = PdfDrawing.Load(path);
            else
            {
                // TUMs xlsx:同時當作表單讀入 (表單填入頁可直接使用)
                SgForm f = SgForm.Load(path);
                form = f; formCard.FileName = f.FileName; formCard.Invalidate();
                if (topTums != null) { topTums.FileName = f.FileName; topTums.Invalidate(); }
                d = PdfDrawing.FromForm(f);
            }
        }
        catch (Exception ex) { SetStatus(false, "讀取單線圖失敗:" + ex.Message); return; }
        pdf = d; pdfPath = path.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) ? null : path; try { UpdateMailPreview(); } catch (Exception) { } lastFlowKey = ""; chamIdx.Clear(); fillDone = false; autoGas = true; UpdateOpenBtn();
        lvPdf.Items.Clear();
        foreach (PdfGroup g in d.Groups)
            lvPdf.Items.Add(new ListViewItem(new string[] { g.Gas, g.PipeSize, g.Code, g.PF + (g.PFAlt.Length > 0 ? " (另有 " + g.PFAlt + ")" : ""), g.ChamberId }));
        pdfCard.FileName = d.FileName; pdfCard.Invalidate();
        if (form != null) { try { RunFormCompare(); } catch (Exception) { } }
        lblPdfInfo.Text = d.FileName + "\nTOOL ID:" + (d.Tool.Length > 0 ? d.Tool : "(讀不到)") + "    ODD:" + (d.Odd.Length > 0 ? d.Odd : "(讀不到)")
            + "\nDEPT:" + (d.Dept.Length > 0 ? d.Dept : "(讀不到)") + "  EQ(K):" + (d.Eq.Length > 0 ? d.Eq : "(讀不到)") + "  柱位:" + (d.Pos.Length > 0 ? d.Pos : "(讀不到)")
            + "\n區域/樓層:" + (d.AreaCode.Length > 0 ? d.AreaCode + "/" + d.Floor : "(讀不到)") + "\nSpecial Gas:" + d.Groups.Count + " 組,氣體 " + d.GasNames().Count + " 種";

        // 1. 自動填寫頁
        if (d.Tool.Length > 0) fb[1].Text = d.Tool;
        if (d.Odd.Length > 0) fb[9].Text = d.Odd;
        if (d.Dept.Length > 0) fb[0].Text = MapDept(d.Dept, d.AreaCode);          // DEPT = AREA/DEPT (A1/A2 用簡稱)
        if (d.Eq.Length > 0) fb[6].Text = d.Eq;              // EQ(K) = PHASE/EQ(K)
        if (d.Pos.Length > 0) { fb[3].Text = d.Pos; tbPos.Text = d.Pos; }   // 機台柱位 / 篩選頁 6. 柱位

        // 2. 篩選頁:GAS Name 限定、VMB Area 預設、自動篩空
        pdfGases = d.GasNames();
        string note = "";
        try
        {
            // 1. VMB Scada Status、2. Tool Location 先依單線圖設定
            try { ReloadLists(); } catch (Exception) { }
            string scNote = "", locNote = "";
            if (d.AreaCode.Length > 0)
            {
                string bestSc = null;
                for (int i = 1; i < cbScada.Items.Count; i++)
                {
                    string it = ((string)cbScada.Items[i]).Trim();
                    if (it.Length == 0 || NaLike(it)) continue;
                    if (d.AreaCode.StartsWith(it, StringComparison.OrdinalIgnoreCase)
                        && (d.AreaCode.Length == it.Length || !char.IsDigit(d.AreaCode[it.Length])))
                        if (bestSc == null || it.Length > bestSc.Length) bestSc = (string)cbScada.Items[i];
                }
                if (bestSc != null) cbScada.SelectedItem = bestSc; else scNote = " 找不到符合「" + d.AreaCode + "」的 VMB Scada Status,請手動選擇。";
            }
            string wantLoc = "";
            foreach (PdfGroup g0 in d.Groups) if (g0.Floor.Length > 0) { wantLoc = g0.Floor; break; }
            if (wantLoc.Length == 0 && d.Floor.Length > 1)
            {
                int ln; if (int.TryParse(d.Floor.Substring(1), out ln)) wantLoc = (ln % 10 == 0 ? (ln / 10).ToString() : ln.ToString()) + "F";
            }
            if (wantLoc.Length > 0 && cbLoc.Items.Count > 1)
            {
                string bestLoc = null;
                for (int i = 1; i < cbLoc.Items.Count; i++)
                    if (string.Equals(((string)cbLoc.Items[i]).Trim(), wantLoc, StringComparison.OrdinalIgnoreCase)) { bestLoc = (string)cbLoc.Items[i]; break; }
                if (bestLoc != null) cbLoc.SelectedItem = bestLoc; else locNote = " 找不到 Tool Location「" + wantLoc + "」,請手動選擇。";
            }
            note += scNote + locNote;

            FilterStage1();
            if (stage1Done)
            {
                // 3. VMB Area:先比對區域,再用樓層縮小 (樓層對不上就保留該區域全部)
                List<string> match = new List<string>();
                if (d.AreaCode.Length > 0)
                {
                    List<string> byArea = new List<string>();
                    foreach (string it in mcArea.Items)
                    {
                        string tok = it.Trim().Split(new char[] { ' ' })[0];
                        if (string.Equals(tok, d.AreaCode, StringComparison.OrdinalIgnoreCase)) byArea.Add(it);
                    }
                    if (byArea.Count == 0)
                        foreach (string it in mcArea.Items)
                        {
                            string tok = it.Trim().Split(new char[] { ' ' })[0];
                            if (tok.Length > 0 && d.AreaCode.StartsWith(tok + "-", StringComparison.OrdinalIgnoreCase)) byArea.Add(it);
                        }
                    if (d.Floor.Length > 0)
                        foreach (string fl in FloorTargets(d.Floor))                // 依序嘗試:L50 → L40、L30 → L20、L10、原樓層
                        {
                            foreach (string it in byArea)
                                if (Regex.IsMatch(it, "(?<!\\d)" + Regex.Escape(fl) + @"(?!\d)", RegexOptions.IgnoreCase)) match.Add(it);
                            if (match.Count > 0) break;
                        }
                    if (match.Count == 0) match = byArea;
                }
                if (match.Count == 0) note += " 找不到符合「" + d.AreaCode + "/" + d.Floor + "」的 VMB Area,請手動選擇。";
                // 單線圖上的氣體在目前選的區域沒有空位時 (例如 2%H2/Ar(EUV) 只在 L20 P1-EUV),自動加選有該氣體空位的區域
                string scSel = cbScada.SelectedIndex > 0 ? (string)cbScada.SelectedItem : null;
                string loSel = cbLoc.SelectedIndex > 0 ? (string)cbLoc.SelectedItem : null;
                List<string> added = new List<string>();
                if (match.Count > 0)
                    foreach (string gname in pdfGases)
                    {
                        bool has0 = false;
                        foreach (string[] r in avail)
                            if (GasBaseEq(r[3], gname) && InList(match, r[2])) { has0 = true; break; }
                        if (has0) continue;
                        foreach (string[] r in avail)
                        {
                            if (!GasBaseEq(r[3], gname)) continue;
                            if (scSel != null && !Eq(r[0], scSel)) continue;
                            if (loSel != null && !Eq(r[1], loSel)) continue;
                            if (!InList(match, r[2]) && InList(new List<string>(mcArea.Items), r[2])) { match.Add(r[2]); added.Add(r[2] + "(" + gname + ")"); }
                        }
                    }
                mcArea.SetSelected(match);
                UpdateGasList();
                if (added.Count > 0) note += " 已加選區域:" + string.Join("、", added.ToArray()) + "。";
                List<string> missing = new List<string>();
                foreach (string gname in pdfGases)
                {
                    bool has = false;
                    foreach (string[] r in avail)
                        if (GasBaseEq(r[3], gname) && (match.Count == 0 || InList(match, r[2]))) { has = true; break; }
                    if (!has) missing.Add(gname);
                }
                if (missing.Count > 0) note += " 這些氣體在 Book 沒有空位:" + string.Join("、", missing.ToArray()) + "。";
            }
        }
        catch (Exception ex) { note = " (Excel 篩選未執行:" + Xl.Msg(ex) + ")"; }
        tabs.SelectedIndex = 0;
        string imp = "已匯入單線圖:TOOL ID " + d.Tool + "、ODD " + d.Odd + "、" + d.AreaCode + "/" + d.Floor + ",氣體 " + pdfGases.Count + " 種。已篩選 Supply Status 為空。" + note;
        SetStatus(true, imp);
        try { ApplyPdfFlow(false); } catch (Exception) { }
        // 下一步:從第一種氣體開始自動篩選
        try { if (stage1Done) AutoPickGas(0, imp); else autoGas = false; }
        catch (Exception ex) { autoGas = false; SetStatus(true, imp + " (自動篩選氣體未執行:" + Xl.Msg(ex) + ")"); }
        RefreshSteps();
        if (tbPos.Text.Trim().Length == 0)
            SetStatus(false, "匯入失敗:柱位沒有填!TUMs 表讀不到機台柱位,無法找最近點。請在「6. 柱位」手動填入 (例如 6/t、6.5/f、65f0),再按「篩選並找最近點」。");
    }

    // 單線圖樓層 → Book 的 VMB Area 樓層 (Port 點的位置):L50 的 port 在 L40/L30;L30 的 port 在 L20/L10
    static List<string> FloorTargets(string floor)
    {
        List<string> l = new List<string>();
        string f = (floor ?? "").Trim().ToUpper();
        if (f == "L50") { l.Add("L40"); l.Add("L30"); }
        else if (f == "L30") { l.Add("L20"); l.Add("L10"); }
        if (f.Length > 0) l.Add(f);
        return l;
    }

    // AREA/DEPT → DEPT:A1/A2 用簡稱 (DF/CVD/DE),其他區域去掉「F16」只留部門名稱
    static string MapDept(string dept, string area)
    {
        string t = Regex.Replace(dept.Trim(), @"^F\d+N?\s+", "", RegexOptions.IgnoreCase).Trim().ToUpper();
        if (t.IndexOf("WET", StringComparison.Ordinal) >= 0) return "WET";      // WET PROCESS 一律簡稱 WET
        bool a12 = Regex.IsMatch(area ?? "", @"^A[12](?!\d)", RegexOptions.IgnoreCase);
        if (a12)
        {
            if (t.IndexOf("DIFFUSION", StringComparison.Ordinal) >= 0) return "DF";
            if (t.IndexOf("DRY ETCH", StringComparison.Ordinal) >= 0) return "DE";
            if (t.IndexOf("CVD", StringComparison.Ordinal) >= 0) return "CVD";
        }
        return t;
    }

    static bool NaLike(string t) { return string.Equals(t.Trim(), "NA", StringComparison.OrdinalIgnoreCase); }

    void ClearPdf()
    {
        pdf = null; pdfGases = null; lastFlowKey = ""; chamIdx.Clear(); fillDone = false; autoGas = false; UpdateOpenBtn();
        lvPdf.Items.Clear();
        lblPdfInfo.Text = "尚未匯入單線圖。";
        pdfCard.FileName = ""; pdfCard.Invalidate();
        if (stage1Done) UpdateGasList();
        SetStatus(true, "已清除單線圖,GAS Name 恢復為全部可選。");
    }

    Dictionary<string, int> chamIdx = new Dictionary<string, int>();
    static int ChamberCount(List<PdfGroup> gs)
    {
        List<string> d = new List<string>();
        foreach (PdfGroup g in gs) { string k = K(g.Chamber); if (k.Length > 0 && !d.Contains(k)) d.Add(k); }
        return d.Count;
    }

    // 寫入成功後:同一種氣體在單線圖上有幾組 (例:PM1~PM4、CHA~CHC、MF x3),就依序輪流寫幾次;
    // 全部寫完就跳回「篩選」頁,換下一種氣體自動篩選;所有氣體都寫完,步驟 3 打勾並跳到「機台點位資訊」
    void AdvanceChamber() { AdvanceChamber(1); }
    void AdvanceChamber(int n)
    {
        try
        {
            if (pdf == null || fcGas == null || fcGas.Value == null) return;
            string gas = fcGas.Value.Split(new char[] { '\u0001' })[0];
            List<PdfGroup> gs = new List<PdfGroup>();
            foreach (PdfGroup g in pdf.Groups) if (GasBaseEq(g.Gas, gas)) gs.Add(g);
            if (gs.Count == 0) return;
            int idx; chamIdx.TryGetValue(K(gas), out idx);
            idx += Math.Max(1, n);
            chamIdx[K(gas)] = idx;
            if (idx >= gs.Count)
            {
                if (autoGas) { GoNextGas(gas); return; }
                if (gs.Count < 2) return;
            }
            if (gs.Count >= 2) ApplyPdfFlow(true);
        }
        catch (Exception) { }
    }

    // 從單線圖的第 first 種氣體開始,找到 Book 清單裡有的氣體,帶入並自動篩選
    void AutoPickGas(int first, string prefixNote)
    {
        if (pdfGases == null || fcGas == null || !stage1Done) return;
        List<string> skipped = new List<string>();
        for (int i = first; i < pdfGases.Count; i++)
        {
            string pg = pdfGases[i];
            string hit = fcGas.FirstWhere(delegate (string x) { return x != FilterCombo.AllText && GasBaseEq(x, pg); });
            if (hit == null) { skipped.Add(pg); continue; }
            fcGas.Cb.Text = hit;
            tabs.SelectedIndex = 0;
            lastFlowKey = "";
            try { ApplyPdfFlow(true); } catch (Exception) { }
            FindNearest();
            string tail = " 已自動篩選第 " + (i + 1) + "/" + pdfGases.Count + " 種氣體:" + hit + (skipped.Count > 0 ? " (Book 沒有空位而略過:" + string.Join("、", skipped.ToArray()) + ")" : "") + "。選好閥箱後到「自動填寫」寫入。";
            SetStatus(true, (prefixNote ?? "") + tail);
            return;
        }
        // 剩下的氣體都找不到:視為完成
        FinishAutoGas(skipped.Count > 0 ? "Book 沒有空位而略過:" + string.Join("、", skipped.ToArray()) + "。" : "");
    }

    void GoNextGas(string curGas)
    {
        int cur = -1;
        for (int i = 0; i < pdfGases.Count; i++) if (GasBaseEq(pdfGases[i], curGas)) { cur = i; break; }
        string done = "「" + curGas + "」已寫完。";
        if (cur < 0 || cur + 1 >= pdfGases.Count) { FinishAutoGas(done); return; }
        AutoPickGas(cur + 1, done);
    }

    void FinishAutoGas(string note)
    {
        fillDone = true;
        autoGas = false;
        UpdateOpenBtn();
        RefreshSteps();
        SetStatus(true, note + "單線圖上的氣體都已處理完,篩選填寫完成。可切到「點位 / 表單」繼續。");
    }

    // A3 / A3-2 區:這組有好幾個腔體 (PM1,2,3 或 CH-A,B,C-L1) 就是有開Tee → 自動勾「開Tee」、數量=腔體數、每格各填一個腔體
    bool teeAuto;
    void ApplyTeeFromGroup(PdfGroup g)
    {
        if (chkTee == null) return;
        bool a3 = pdf != null && Regex.IsMatch(pdf.AreaCode ?? "", @"^A3", RegexOptions.IgnoreCase);
        int n = g.ChamberList != null ? g.ChamberList.Count : 0;
        if (a3 && n >= 2 && n <= 12)
        {
            chkTee.Checked = true;
            numTee.Value = n;
            RebuildTeeBoxes();
            for (int k = 0; k < n && k < teeBoxes.Count; k++) teeBoxes[k].Text = g.ChamberList[k];
            teeAuto = true;
        }
        else if (teeAuto) { chkTee.Checked = false; teeAuto = false; }
    }

    // 依「篩選」頁選的氣體,把單線圖上的壓力/流量帶入「自動填寫」
    void ApplyPdfFlow(bool force)
    {
        if (pdf == null || fcGas == null) return;
        string gv = fcGas.Value;
        if (gv == null) return;
        string gas = gv.Split(new char[] { '\u0001' })[0];
        List<PdfGroup> gs = new List<PdfGroup>();
        foreach (PdfGroup g in pdf.Groups) if (GasBaseEq(g.Gas, gas)) gs.Add(g);
        if (gs.Count == 0) return;
        PdfGroup pick = gs[0];
        string stk = cbStick != null ? cbStick.Text : "";
        bool byCode = false;
        foreach (PdfGroup g in gs) if (stk.Length > 0 && g.Code.Length > 0 && stk.IndexOf(g.Code, StringComparison.OrdinalIgnoreCase) >= 0) { pick = g; byCode = true; break; }
        // 同一個氣體在圖上有好幾個 TPOC (例:PM3、PM4):依序輪流,每寫入一次就換下一個
        int slot = 0;
        if (!byCode && gs.Count > 1)
        {
            int idx; chamIdx.TryGetValue(K(gas), out idx);
            slot = idx % gs.Count; pick = gs[slot];
        }
        string key = gas + "|" + pick.Code + "|" + pick.ChamberId + "|" + pick.Chamber;
        if (!force && key == lastFlowKey) return;
        lastFlowKey = key;
        if (pick.Pressure.Length == 0) return;
        fb[4].Text = pick.Pressure;
        fb[5].Text = pick.Flow;
        if (pick.Chamber.Length > 0) fb[2].Text = pick.Chamber;
        try { ApplyTeeFromGroup(pick); } catch (Exception) { }
        SetStatus(true, "單線圖 " + pick.Gas + " " + pick.PipeSize + ":壓力 " + pick.Pressure + " / 流量 " + pick.Flow
            + "(已帶入自動填寫)" + (!byCode && gs.Count > 1 ? "。此氣體在圖上有 " + gs.Count + " 組,現在是第 " + (slot + 1) + " 組:" + pick.Chamber + " (寫入一次後換下一組,寫完 " + gs.Count + " 次換下一種氣體)。" : ""));
    }

    // ===== 機台點位資訊 =====
    static readonly string[] PtsFieldHeaders = { "Source /Tool Code", "CLOM" };
    static readonly string[] PtsFieldNames = { "機台名稱", "機台簡碼" };
    static readonly string[] PtsCues = { "KOXDL12300", "機台簡碼 (CLOM / Micap_id)" };

    // 多台輸入的分隔:逗號、頓號、分號、換行。splitSpace = true 時,空白也當作分隔。
    static List<string> SplitTerms(string text, bool splitSpace)
    {
        List<string> list = new List<string>();
        string pat = splitSpace ? @"[\s,，、;；]+" : @"[\r\n,，、;；]+";
        foreach (string t in Regex.Split(text, pat))
        {
            string x = t.Trim();
            if (x.Length > 0 && !InList(list, x)) list.Add(x);
        }
        return list;
    }

    // 空白一律視為一個空格再比對 (SCOUT  DX 與 SCOUT DX 視為相同)
    static string Sq(string s) { return Regex.Replace(s, @"\s+", " ").Trim(); }

    static void MatchTerms(SheetData sd, int cField, List<string> terms, bool exact,
        out List<int> hitRows, out List<int> hitTerm, out int[] termCount, out List<string> vals)
    {
        hitRows = new List<int>();
        hitTerm = new List<int>();
        termCount = new int[terms.Count];
        vals = new List<string>();      // 實際符合的儲存格內容 (不重複)
        List<string> sq = new List<string>();
        foreach (string t in terms) sq.Add(Sq(t));
        for (int r = sd.HR + 1; r <= sd.LastRow; r++)
        {
            string v = sd.Cell(r, cField);
            if (v.Length == 0) continue;
            string vq = Sq(v);
            int ti = -1;
            for (int k = 0; k < sq.Count; k++)
            {
                bool m = exact ? Eq(vq, sq[k]) : vq.IndexOf(sq[k], StringComparison.OrdinalIgnoreCase) >= 0;
                if (m) { ti = k; break; }
            }
            if (ti < 0) continue;
            hitRows.Add(r); hitTerm.Add(ti); termCount[ti]++;
            if (!InList(vals, v)) vals.Add(v);
        }
    }

    // ===== 合併頁:機台點位資訊 + 使用率 (左) / 表單填入 + Mail (右),橫式可縮放 =====
    static Label HeadLabel(string text, int x, int y)
    { return new Label { Text = text, Location = new Point(x, y), AutoSize = true, ForeColor = Ui.Teal, Font = new Font("Microsoft JhengHei UI", 10f, FontStyle.Bold) }; }
    static Label SmallLabel(string text, int x, int y)
    { return new Label { Text = text, Location = new Point(x, y), AutoSize = true, ForeColor = Color.DimGray, Font = new Font("Microsoft JhengHei UI", 8.5f) }; }
    const AnchorStyles ALR = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
    const AnchorStyles AALL = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom;
    const AnchorStyles ABLR = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;

    void BuildDataPage(TabPage p)
    {
        // 拖放卡片的狀態仍由這幾個物件記錄 (實際拖入口在「篩選填寫」頁最上方,也可直接拖到視窗任何地方)
        bookCard = new DropCard { Size = new Size(10, 10) };
        bookCard2 = new DropCard { Size = new Size(10, 10) };
        formCard = new DropCard { Size = new Size(10, 10) };
        usageCard = new DropCard { Size = new Size(10, 10) };
        // 舊的「機台點位篩選」欄位不顯示 (內部仍保留,輸出圖片等功能會用到機台碼)
        cbField = new RoundCombo { DropDownStyle = ComboBoxStyle.DropDownList }; cbField.Items.AddRange(new object[] { "機台名稱 (Source /Tool Code、EQ Name)", "機台簡碼 / 別名 (CLOM、Micap_id)" }); cbField.SelectedIndex = 0;
        chkExact = new RoundCheck { Text = "完全符合", Checked = true };
        tbToolQ = new TextBox { Multiline = true };
        lblPts = new Label();
        lvPts = new ListView { View = View.Details };
        lvPts.Columns.Add("機台 / 簡碼", 100); lvPts.Columns.Add("GAS Name", 80); lvPts.Columns.Add("氣源點", 200);

        TableLayoutPanel root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4, Padding = new Padding(10, 10, 10, 4) };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 168));     // 使用率 | Mail
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 46));      // 表單工具列
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));      // 表單清單
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 84));      // 說明
        p.Controls.Add(root);

        // 1. 工具列
        FlowLayoutPanel bar = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = new Padding(0) };
        Label t1 = new Label { Text = "TUMs 表單比對 / 填入", AutoSize = true, ForeColor = Ui.Teal, Font = new Font("Microsoft JhengHei UI", 10.5f, FontStyle.Bold), Margin = new Padding(0, 9, 24, 0) };
        Button wr = new RoundButton { Text = "寫入表單", Size = new Size(110, 34), Primary = true, Margin = new Padding(0, 2, 8, 0) };
        wr.Click += delegate { Run(WriteFormToExcel); };
        Button re = new RoundButton { Text = "重新比對", Size = new Size(110, 34), Margin = new Padding(0, 2, 8, 0) };
        re.Click += delegate { Run(RunFormCompare); };
        Button cl = new RoundButton { Text = "全部清除", Size = new Size(110, 34), Margin = new Padding(0, 2, 8, 0) };
        cl.Click += delegate
        {
            form = null; bookFile = null; usageFile = null; cmp.Clear(); lvForm.Items.Clear();
            if (topTums != null) { topTums.FileName = ""; topTums.Invalidate(); topBook.FileName = ""; topBook.Invalidate(); topUsage.FileName = ""; topUsage.Invalidate(); }
            formCard.FileName = ""; bookCard.FileName = ""; bookCard2.FileName = ""; usageCard.FileName = "";
            lblFormInfo.Text = ""; lblFormDetail.Text = ""; lblUsage.Text = "";
        };
        bar.Controls.Add(t1); bar.Controls.Add(wr); bar.Controls.Add(re); bar.Controls.Add(cl);
        root.Controls.Add(bar, 0, 1);

        // 2. 表單清單 (滿版)
        lvForm = new ListView { View = View.Details, FullRowSelect = true, HideSelection = false, MultiSelect = true, Font = new Font("Microsoft JhengHei UI", 9.5f) };
        lvForm.Columns.Add("狀態", 62); lvForm.Columns.Add("TPOC", 78); lvForm.Columns.Add("氣體", 62);
        lvForm.Columns.Add("Take_Off_No", 130); lvForm.Columns.Add("壓力/流量", 100);
        lvForm.SelectedIndexChanged += delegate { ShowFormDetail(); };
        lvForm.SizeChanged += delegate
        {
            int tot = Math.Max(200, lvForm.ClientSize.Width - SystemInformation.VerticalScrollBarWidth - 2);
            float[] fw2 = { 12, 16, 16, 34, 22 };
            for (int i = 0; i < 5; i++) lvForm.Columns[i].Width = (int)(tot * fw2[i] / 100f);
        };
        Control bxF = RoundBox.Box(lvForm); bxF.Dock = DockStyle.Fill; bxF.Margin = new Padding(0, 4, 0, 4);
        root.Controls.Add(bxF, 0, 2);

        // 3. 說明
        TableLayoutPanel info = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = new Padding(0) };
        info.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); info.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        lblFormInfo = new NoteBox { Dock = DockStyle.Fill, Margin = new Padding(0, 0, 6, 0) };
        lblFormDetail = new NoteBox { Dock = DockStyle.Fill, Margin = new Padding(6, 0, 0, 0) };
        info.Controls.Add(lblFormInfo, 0, 0); info.Controls.Add(lblFormDetail, 1, 0);
        root.Controls.Add(info, 0, 3);

        // 4. 下排:使用率 | Mail
        TableLayoutPanel low = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = new Padding(0) };
        low.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); low.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        Panel U = new Panel { Dock = DockStyle.Fill, Margin = new Padding(0, 0, 8, 0) };
        Panel M = new Panel { Dock = DockStyle.Fill, Margin = new Padding(8, 0, 0, 0) };
        low.Controls.Add(U, 0, 0); low.Controls.Add(M, 1, 0);
        root.Controls.Add(low, 0, 0);

        U.Controls.Add(new Panel { Location = new Point(0, 0), Size = new Size(2000, 1), BackColor = Ui.Line, Anchor = ALR });
        U.Controls.Add(HeadLabel("使用率表單填入", 0, 10));
        U.Controls.Add(SmallLabel("機台碼", 0, 50));
        tbUTool = new TextBox { Size = new Size(160, 28) };
        Control bxU1 = RoundBox.Box(tbUTool); bxU1.Location = new Point(56, 46); bxU1.Size = new Size(170, 28); U.Controls.Add(bxU1);
        U.Controls.Add(SmallLabel("排點日期", 244, 50));
        tbUDate = new TextBox { Size = new Size(140, 28) };
        Control bxU2 = RoundBox.Box(tbUDate); bxU2.Location = new Point(310, 46); bxU2.Size = new Size(150, 28); U.Controls.Add(bxU2);
        Button wu = new RoundButton { Text = "寫入使用率", Location = new Point(0, 84), Size = new Size(130, 34), Primary = true };
        wu.Click += delegate { Run(WriteUsage); };
        Button wuImg = new RoundButton { Text = "輸出使用率圖片", Location = new Point(138, 84), Size = new Size(150, 34) };
        wuImg.Click += delegate { Run(ExportUsagePicture); };
        Button picU = new RoundButton { Text = "輸出機台點位圖片", Location = new Point(296, 84), Size = new Size(150, 34) };
        picU.Click += delegate { Run(delegate { ExportBookPicture("tool"); }); };
        U.Controls.Add(wu); U.Controls.Add(wuImg); U.Controls.Add(picU);
        lblUsage = new NoteBox { Location = new Point(0, 124), Size = new Size(470, 38), Anchor = ALR };
        U.Controls.Add(lblUsage);

        M.Controls.Add(new Panel { Location = new Point(0, 0), Size = new Size(2000, 1), BackColor = Ui.Line, Anchor = ALR });
        M.Controls.Add(HeadLabel("Mail 資訊", 0, 10));
        cbMail = new RoundCombo { Location = new Point(0, 44), Size = new Size(136, 28), DropDownStyle = ComboBoxStyle.DropDownList };
        cbMail.Items.AddRange(new object[] { "預排信", "修改信", "確認信" });
        cbMail.SelectedIndex = 0;
        cbMail.SelectedIndexChanged += delegate { UpdateMailPreview(); };
        M.Controls.Add(cbMail);
        string[] mt = { "複製收件者", "複製 CC", "複製標題", "複製內文" };
        for (int i = 0; i < 4; i++)
        {
            Button mb = new RoundButton { Text = mt[i], Location = new Point(144 + i * 92, 41), Size = new Size(88, 34) };
            int k = i;
            mb.Click += delegate
            {
                if (k == 0) Run(delegate { CopyMailList("收件者", "收件者"); });
                else if (k == 1) Run(delegate { CopyMailList("CC", "CC"); });
                else Run(delegate { CopyMailText(k == 2); });
            };
            M.Controls.Add(mb);
        }
        lblMail = new Label { Location = new Point(0, 86), Size = new Size(500, 70), ForeColor = Color.DimGray, Font = new Font("Microsoft JhengHei UI", 9f), AutoEllipsis = false, Anchor = ALR };
        M.Controls.Add(lblMail);
        UpdateMailPreview();
    }

    // ===== Mail 資訊:收件者清單放在 exe 旁邊的「Mail收件者.txt」(不放進原始碼,避免個資公開) =====
    RoundCombo cbMail;
    Label lblMail;
    const string MailFile = "Mail\u6536\u4ef6\u8005.txt";

    static string MailPath() { return System.IO.Path.Combine(System.IO.Path.GetDirectoryName(Application.ExecutablePath), MailFile); }

    static string CleanMailLine(string ln)
    {
        ln = ln.Trim();
        ln = Regex.Replace(ln, @"^\d+\s*[\.\u3001\)]\s*", "");                         // 去掉 1. 2. 3.
        ln = ln.TrimEnd(new char[] { '\u3001', ',', ';', '\uFF1B', ' ', '\t' });          // 去掉結尾的 、 , ;
        return ln.Trim();
    }

    // 區段:[收件者]、[CC];回傳該區段的地址 (以 "; " 相連,Outlook 可直接貼上)
    static string ReadMailList(string section, out bool fileMissing)
    {
        fileMissing = false;
        string path = MailPath();
        if (!System.IO.File.Exists(path)) { fileMissing = true; return ""; }
        string[] lines = System.IO.File.ReadAllText(path, Encoding.UTF8).Replace("\r", "").Split(new char[] { '\n' });
        List<string> got = new List<string>();
        bool inSec = false;
        foreach (string raw in lines)
        {
            string t = raw.Trim();
            if (t.StartsWith("[") && t.EndsWith("]")) { inSec = string.Equals(t.Substring(1, t.Length - 2).Trim(), section, StringComparison.OrdinalIgnoreCase); continue; }
            if (!inSec || t.Length == 0 || t.StartsWith("#")) continue;
            string c = CleanMailLine(t);
            if (c.Length > 0) got.Add(c);
        }
        return string.Join("; ", got.ToArray());
    }

    void CopyMailList(string section, string label)
    {
        bool missing;
        string text = ReadMailList(section, out missing);
        if (missing)
        {
            try
            {
                System.IO.File.WriteAllText(MailPath(), "# 每行一位,格式:名稱 <信箱>;可以保留 1. 2. 3. 與結尾的頓號,複製時會自動去掉。\r\n[\u6536\u4ef6\u8005]\r\n\r\n[CC]\r\n", new UTF8Encoding(true));
            }
            catch (Exception) { }
            SetStatus(false, "找不到「" + MailFile + "」,已在 exe 旁建立空白範本,請把收件者與 CC 貼進去再按一次。");
            return;
        }
        if (text.Length == 0) { SetStatus(false, MailFile + " 的 [" + section + "] 區段是空的。"); return; }
        Clipboard.SetText(text);
        SetStatus(true, "已複製" + label + " (" + text.Split(new char[] { ';' }).Length + " 位),可直接貼到信件。");
    }

    // ---- 從 Excel (Book) 讀信件需要的資料:篩選機台點位時順便記下 ----
    class PtsInfo { public string Key = "", Tool = "", Micap = "", Pos = "", Odd = "", Dept = "", Sched = "", Area = ""; }
    List<PtsInfo> ptsInfo = new List<PtsInfo>();
    string ptsBook = "";

    // 日期:Excel 的日期可能是序號 (46309) 或文字 (2026/10/14、261014)
    static string XlDate(string v)
    {
        v = (v ?? "").Trim();
        if (v.Length == 0) return "";
        double d;
        if (double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out d) && d > 30000 && d < 80000)
            return DateTime.FromOADate(d).ToString("yyyy/MM/dd", CultureInfo.InvariantCulture);
        Match m = Regex.Match(v, @"(\d{4})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*(\d{1,2})");
        if (m.Success) return m.Groups[1].Value + "/" + int.Parse(m.Groups[2].Value).ToString("00") + "/" + int.Parse(m.Groups[3].Value).ToString("00");
        m = Regex.Match(v, @"^(\d{2})(\d{2})(\d{2})$");
        if (m.Success) return "20" + m.Groups[1].Value + "/" + m.Groups[2].Value + "/" + m.Groups[3].Value;
        return v;
    }

    void CollectMailInfo(SheetData sd, List<int> hitRows, int cField)
    {
        try
        {
            ptsBook = sd.BookName ?? "";
            int cSrc, cMic, cPos, cOdd, cDept, cSch, cLoc, cArea;
            sd.Find("Source /Tool Code", out cSrc); sd.Find("CLOM", out cMic); sd.Find("機台柱位", out cPos);
            sd.Find("ODD Date", out cOdd); sd.Find("DEPT", out cDept); sd.Find("承商排點日期", out cSch);
            sd.Find("Tool Location", out cLoc); sd.Find("VMB Area", out cArea);
            ptsInfo = new List<PtsInfo>();
            foreach (int r in hitRows)
            {
                string tool = sd.Cell(r, cSrc > 0 ? cSrc : cField), key = sd.Cell(r, cField);
                PtsInfo pi = null;
                foreach (PtsInfo q in ptsInfo) if (q.Tool == tool) { pi = q; break; }
                if (pi == null) { pi = new PtsInfo(); pi.Tool = tool; ptsInfo.Add(pi); }
                if (pi.Key.Length == 0) pi.Key = key;
                if (pi.Micap.Length == 0) pi.Micap = sd.Cell(r, cMic);
                if (pi.Pos.Length == 0) pi.Pos = sd.Cell(r, cPos);
                if (pi.Odd.Length == 0) pi.Odd = XlDate(sd.Cell(r, cOdd));
                if (pi.Dept.Length == 0) pi.Dept = sd.Cell(r, cDept);
                if (pi.Sched.Length == 0) pi.Sched = XlDate(sd.Cell(r, cSch));
                if (pi.Area.Length == 0)
                    foreach (int c in new int[] { cLoc, cArea })
                    {
                        Match am = Regex.Match(sd.Cell(r, c), @"A\d+-\d+[A-Za-z]?", RegexOptions.IgnoreCase);
                        if (am.Success) { pi.Area = am.Value.ToUpper(); break; }
                    }
            }
        }
        catch (Exception) { }
        UpdateMailPreview();
    }

    // 還沒篩選過、但已知機台 (表單/單線圖) 時,自動去 Excel 找一次
    void LoadMailInfoFor(string tool)
    {
        try
        {
            SheetData sd = SheetData.Load(null);
            int cSrc = sd.Need("Source /Tool Code");
            List<int> hr, ht; int[] tc; List<string> vals;
            MatchTerms(sd, cSrc, new List<string> { tool }, true, out hr, out ht, out tc, out vals);
            if (hr.Count > 0) CollectMailInfo(sd, hr, cSrc);
        }
        catch (Exception) { }
    }

    // 目前要用哪一台的 Excel 資料:清單選取的那一列優先,否則第一台
    PtsInfo PickPtsInfo()
    {
        if (ptsInfo.Count == 0) return null;
        if (lvPts != null && lvPts.SelectedItems.Count > 0)
        {
            string k = lvPts.SelectedItems[0].SubItems[0].Text;
            foreach (PtsInfo q in ptsInfo) if (q.Key == k || q.Tool == k) return q;
        }
        return ptsInfo[0];
    }

    // 信件資料:這次篩選讀到的 Excel 優先,不足的由匯入的表單 (圖框)、單線圖補
    class MailData { public string Micap = "", Tool = "", Pos = "", Bay = "", Odd = "", Area = "", Dept = "", Book = "", Sched = "", Src = ""; }

    string TumsTool()
    {
        string t = "";
        if (form != null) { t = form.Pick("LOCATION_ID", "EQ Name"); if (t.Length == 0) t = form.Tool; }
        if (t.Length == 0 && pdf != null) t = pdf.Tool;
        return t ?? "";
    }

    MailData GetMailData()
    {
        MailData m = new MailData();
        PtsInfo px = PickPtsInfo();
        string tumsTool = TumsTool();
        // 匯入 TUMs 表後,篩選結果裡沒選取、而且不是同一台機台的 Excel 資料就不用,改用 TUMs 表的資料
        if (px != null && tumsTool.Length > 0 && K(px.Tool) != K(tumsTool) && !(lvPts != null && lvPts.SelectedItems.Count > 0)) px = null;
        if (px != null)
        {
            m.Tool = px.Tool; m.Micap = px.Micap; m.Pos = px.Pos; m.Odd = px.Odd; m.Dept = px.Dept; m.Area = px.Area; m.Sched = px.Sched;
            m.Book = ptsBook; m.Src = "Excel";
        }
        if (form != null)
        {
            if (m.Micap.Length == 0) m.Micap = form.Pick("Micap No.", "Micap_id", "MICAP_ID");
            if (m.Tool.Length == 0) { m.Tool = form.Pick("LOCATION_ID", "EQ Name"); if (m.Tool.Length == 0) m.Tool = form.Tool; }
            if (m.Pos.Length == 0) { m.Pos = form.Pick("\u67f1\u4f4d"); m.Bay = form.Pick("BAY\u4f4d", "Bay ID"); }
            else if (m.Bay.Length == 0 && string.Equals(m.Tool, form.Pick("LOCATION_ID", "EQ Name"), StringComparison.OrdinalIgnoreCase)) m.Bay = form.Pick("BAY\u4f4d", "Bay ID");
            if (m.Odd.Length == 0) m.Odd = form.Pick("\u6703\u52d8\u65e5\u671f", "MiCAP ODD");
            if (m.Area.Length == 0) m.Area = form.Pick("\u5340\u57df", "Location");
            if (m.Area.Length == 0) { Match am = Regex.Match(form.Pick("\u5340\u57df/\u6a13\u5c64"), @"^[A-Za-z]\d+(?:-\d+[A-Za-z]?)?"); if (am.Success) m.Area = am.Value; }
            if (m.Dept.Length == 0) m.Dept = form.Pick("AREA/DEPT", "Area");
            if (m.Src.Length == 0) m.Src = "表單";
        }
        if (pdf != null)
        {
            if (m.Tool.Length == 0) m.Tool = pdf.Tool;
            if (m.Micap.Length == 0) m.Micap = pdf.Micap;
            if (m.Pos.Length == 0) m.Pos = pdf.Pos;
            if (m.Odd.Length == 0) m.Odd = pdf.Odd;
            if (m.Area.Length == 0) m.Area = pdf.AreaCode;
            if (m.Dept.Length == 0) m.Dept = pdf.Dept;
        }
        if (bookFile != null && m.Tool.Length > 0)
        {
            foreach (BookRow br in bookFile.Rows)
            {
                if (K(br.Tool) != K(m.Tool)) continue;
                if (m.Micap.Length == 0 && br.Micap.Trim().Length > 0) m.Micap = br.Micap.Trim();
                if (m.Pos.Length == 0 && br.Pos.Trim().Length > 0) m.Pos = br.Pos.Trim();
                if (m.Odd.Length == 0 && br.Odd.Trim().Length > 0) m.Odd = XlDate(br.Odd);
                if (m.Dept.Length == 0 && br.Dept.Trim().Length > 0) m.Dept = br.Dept.Trim();
                if (m.Sched.Length == 0 && br.Sched.Trim().Length > 0) m.Sched = XlDate(br.Sched);
                if (m.Area.Length == 0 && br.Area.Trim().Length > 0) m.Area = br.Area.Trim();
            }
        }
        if (m.Bay.Length == 0 && pdf != null && (m.Tool.Length == 0 || string.Equals(m.Tool, pdf.Tool, StringComparison.OrdinalIgnoreCase))) m.Bay = pdf.Bay;
        Match pb = Regex.Match(m.Pos, @"^(.*?)\s*[\(\uff08]\s*(.+?)\s*[\)\uff09]$");      // Excel 柱位若已寫成 6/B(209W) 就拆開
        if (pb.Success) { m.Pos = pb.Groups[1].Value; if (m.Bay.Length == 0) m.Bay = pb.Groups[2].Value; }
        if (m.Book.Length == 0 && bookFile != null) m.Book = bookFile.FileName;
        if (m.Src.Length == 0 && pdf != null) m.Src = "單線圖";
        return m;
    }

    static string BookTitle(string fileName)
    {
        string n = System.IO.Path.GetFileNameWithoutExtension(fileName ?? "");
        n = Regex.Replace(n, @"^[0-9a-fA-F]{8}-(?=[A-Za-z])", "");                    // 去掉上傳時加的前綴
        n = Regex.Replace(n, @"_(\d{8}(?:-\d+)?)$", "~$1").Replace("_", " ").Replace("~", "_");  // A3-SG_TAKE_OFF_BOOK_20261014 -> A3-SG TAKE OFF BOOK_20261014
        return n;
    }

    // 回傳 false 表示有欄位缺資料 (missing 列出缺什麼)
    void BuildMail(out string subject, out string body, out string missing)
    {
        MailData m = GetMailData();
        List<string> miss = new List<string>();
        string book = BookTitle(m.Book);
        string area = (m.Area ?? "").ToUpper();
        // 排點日期 (「自動填寫」頁、Excel 承商排點日期):Book 檔名沒有日期時才用
        string d8 = "";
        try
        {
            Match dm = Regex.Match(fb[7].Text, @"(\d{4})\s*/\s*(\d{1,2})\s*/\s*(\d{1,2})");
            if (dm.Success) d8 = dm.Groups[1].Value + int.Parse(dm.Groups[2].Value).ToString("00") + int.Parse(dm.Groups[3].Value).ToString("00");
        }
        catch (Exception) { }
        if (d8.Length == 0) { Match sm = Regex.Match(m.Sched, @"(\d{4})/(\d{2})/(\d{2})"); if (sm.Success) d8 = sm.Groups[1].Value + sm.Groups[2].Value + sm.Groups[3].Value; }
        if (book.Length == 0)
        {
            miss.Add("Book");
            string fam0 = Regex.IsMatch(area, @"^A3-2") ? "A3-2-SG" : Regex.IsMatch(area, @"^A[12](?!\d)") ? "A1A2-SG" : "A3-SG";
            book = fam0 + " TAKE OFF BOOK";
        }
        if (!Regex.IsMatch(book, @"_\d{8}")) book += "_" + (d8.Length > 0 ? d8 : "\u3010日期\u3011");
        string dept = MapDept(m.Dept ?? "", area);
        if (dept.Length == 0) { miss.Add("AREA/DEPT"); dept = "\u3010DEPT\u3011"; }
        string micap = m.Micap, tool = m.Tool, odd = m.Odd;
        if (micap.Length == 0) { miss.Add("Micap No."); micap = "\u3010Micap\u3011"; }
        if (tool.Length == 0) { miss.Add("機台"); tool = "\u3010機台\u3011"; }
        if (odd.Length == 0) { miss.Add("ODD"); odd = "\u3010ODD\u3011"; }
        string pos = m.Pos;
        if (pos.Length == 0) { miss.Add("柱位"); pos = "\u3010柱位\u3011"; }
        if (m.Bay.Length > 0) pos += "(" + m.Bay + ")"; else if (m.Pos.Length > 0) miss.Add("Bay位");

        int kind = cbMail.SelectedIndex;                 // 0 預排、1 修改、2 確認
        // 標題依 Book 種類:A3-2 = 排點規則說明_DEPT*1 + 預排確認(2A/2B);A3 = 排點規則說明_DEPT*1;A1A2 = 只有 Book 名稱;確認信只有 Book 名稱
        subject = book;
        if (kind != 2)
        {
            bool a32 = Regex.IsMatch(book, @"^A3-2", RegexOptions.IgnoreCase);
            bool a12 = Regex.IsMatch(book, @"^A1A2", RegexOptions.IgnoreCase) || (!a32 && Regex.IsMatch(book, @"^A[12](?!\d)", RegexOptions.IgnoreCase));
            if (!a12)
            {
                subject += " \u6392\u9ede\u898f\u5247\u8aaa\u660e_" + dept + "*1";
                if (a32)
                {
                    Match a = Regex.Match(area, @"A3-(2[A-Z])");
                    subject += " \u9810\u6392\u78ba\u8a8d(" + (a.Success ? a.Groups[1].Value : "2?") + ")";
                    if (!a.Success) miss.Add("區域 (2A/2B)");
                }
            }
        }
        string tail = kind == 0 ? "\u9810\u6392\u5982\u4e0b" : kind == 1 ? "\u4fee\u6539\u5982\u4e0b" : "\u78ba\u8a8d\u5982\u4e0b";
        body = "Dear sir:\r\nTAKE OFF BOOK \u66f4\u65b0\r\n\u4f7f\u7528\u7387\u66f4\u65b0\u5982\u4e0b\r\n\r\n"
             + micap + " " + tool + " \u67f1\u4f4d" + pos + " ODD " + odd + "\r\n\r\n"
             + micap + " " + tool + " " + tail + "\r\n";
        missing = string.Join("、", miss.ToArray());
    }

    void UpdateMailPreview()
    {
        if (lblMail == null) return;
        try
        {
            string sj, bd, ms; BuildMail(out sj, out bd, out ms);
            MailData md = GetMailData();
            lblMail.Text = (md.Src.Length > 0 ? "[" + md.Src + ":" + md.Tool + "] " : "") + sj;
        }
        catch (Exception) { lblMail.Text = ""; }
    }

    void CopyMailText(bool subjectOnly)
    {
        string tt = TumsTool(); bool match = false;
        foreach (PtsInfo q in ptsInfo) if (K(q.Tool) == K(tt)) match = true;
        if (ptsInfo.Count == 0 || (tt.Length > 0 && !match))        // 還沒篩選過 (或篩選的不是 TUMs 這台):用表單/單線圖的機台自動去 Excel 找
        {
            ptsInfo.Clear();
            string t0 = form != null ? form.Pick("LOCATION_ID", "EQ Name") : "";
            if (t0.Length == 0 && form != null) t0 = form.Tool;
            if (t0.Length == 0 && pdf != null) t0 = pdf.Tool;
            if (t0.Length > 0) LoadMailInfoFor(t0);
        }
        string sj, bd, ms;
        BuildMail(out sj, out bd, out ms);
        Clipboard.SetText(subjectOnly ? sj : bd);
        string note = ms.Length > 0 ? ("\n缺少:" + ms + " (已用【】標示,請貼上後自行補)。可先匯入 Book、表單或單線圖。") : "";
        SetStatus(ms.Length == 0, (subjectOnly ? "已複製標題:" + sj : "已複製內文。") + note);
        UpdateMailPreview();
    }


    // ===== 表單對比 =====
    SgForm form;
    BookFile bookFile;
    DropCard bookCard;
    List<CmpRow> cmp = new List<CmpRow>();
    DropCard formCard;
    NoteBox lblFormInfo, lblFormDetail;
    ListView lvForm;

    DropCard bookCard2, usageCard;
    UsageFile usageFile;
    TextBox tbUTool, tbUDate;
    NoteBox lblUsage;

    // 自動填寫頁的機台碼、排點日期 → 同步到表單填入頁 (A1A2 日期用 2026-12-08,其他用 2026/12/08)
    void SyncUsageFields()
    {
        try
        {
            if (tbUTool == null || tbUDate == null) return;
            string t = fb[1].Text.Trim();
            if (t.Length > 0 && tbUTool.Text != t) tbUTool.Text = t;
            DateTime? d = ParseAnyDate(fb[7].Text);
            if (d.HasValue)
            {
                string f = usageFile != null && usageFile.Family == "A1A2" ? "yyyy-MM-dd" : "yyyy/MM/dd";
                string v = d.Value.ToString(f, CultureInfo.InvariantCulture);
                if (tbUDate.Text != v) tbUDate.Text = v;
            }
        }
        catch (Exception) { }
    }

    void SetBookCards(string name)
    {
        bookCard.FileName = name; bookCard.Invalidate();
        if (topBook != null) { topBook.FileName = name; topBook.Invalidate(); }
        bookCard2.FileName = name; bookCard2.Invalidate();
        if (bookCard3 != null) { bookCard3.FileName = name; bookCard3.Invalidate(); }
    }

    void ImportUsage(string path)
    {
        if (path == null)
        {
            using (OpenFileDialog dlg = new OpenFileDialog { Filter = "使用率 (*.xlsx;*.xlsm)|*.xlsx;*.xlsm", Title = "選擇使用率 xlsx" })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                path = dlg.FileName;
            }
        }
        UsageFile u;
        try { u = UsageFile.Load(path); }
        catch (Exception ex) { SetStatus(false, "讀取使用率檔失敗:" + ex.Message); return; }
        usageFile = u;
        usageCard.FileName = u.FileName; usageCard.Invalidate();
        if (topUsage != null) { topUsage.FileName = u.FileName; topUsage.Invalidate(); }
        if (tabs.SelectedIndex != 0) tabs.SelectedIndex = 1;
        SyncUsageFields();
        lblUsage.Text = "已讀取 (" + u.Family + "),變更說明分頁:" + u.LogSheet;
        SetStatus(true, "已讀取使用率檔 " + u.Family + "。請確認機台碼、排點日期,按「寫入使用率」。");
    }

    string UsageToolCode()
    {
        string t = (tbUTool.Text ?? "").Trim();
        if (t.Length > 0) return t;
        if (form != null && form.Tool.Length > 0) return form.Tool;
        if (pdf != null && pdf.Tool.Length > 0) return pdf.Tool;
        try { return GetMailData().Tool; } catch (Exception) { return ""; }
    }

    DateTime? UsageDate()
    {
        string t = (tbUDate.Text ?? "").Trim();
        if (t.Length == 0) { try { t = fb[7].Text; } catch (Exception) { } }
        if (t.Length == 0) { try { t = GetMailData().Sched; } catch (Exception) { } }
        return ParseAnyDate(t);
    }

    static DateTime? ParseAnyDate(string t)
    {
        Match m = Regex.Match(t ?? "", @"(\d{4})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*(\d{1,2})");
        if (m.Success) { try { return new DateTime(int.Parse(m.Groups[1].Value), int.Parse(m.Groups[2].Value), int.Parse(m.Groups[3].Value)); } catch (Exception) { } }
        m = Regex.Match(t ?? "", @"^\s*(\d{2})(\d{2})(\d{2})\s*$");
        if (m.Success) { try { return new DateTime(2000 + int.Parse(m.Groups[1].Value), int.Parse(m.Groups[2].Value), int.Parse(m.Groups[3].Value)); } catch (Exception) { } }
        m = Regex.Match(t ?? "", @"^\s*(\d{4})(\d{2})(\d{2})\s*$");
        if (m.Success) { try { return new DateTime(int.Parse(m.Groups[1].Value), int.Parse(m.Groups[2].Value), int.Parse(m.Groups[3].Value)); } catch (Exception) { } }
        return null;
    }

    void WriteUsage()
    {
        if (usageFile == null) { SetStatus(false, "請先拖入使用率 xlsx。"); return; }
        if (bookFile == null) { SetStatus(false, "請先拖入 Book xlsx。"); return; }
        string tool = UsageToolCode();
        if (tool.Length == 0) { SetStatus(false, "請在「機台碼」欄輸入機台碼 (或先匯入表單/單線圖)。"); return; }
        DateTime? dt = UsageDate();
        DateTime? odd = null;
        try { odd = ParseAnyDate(GetMailData().Odd); } catch (Exception) { }
        UsageFile u;
        try { u = UsageFile.Load(usageFile.Path); }       // 重新讀,避免用到舊內容
        catch (Exception ex) { SetStatus(false, "讀取使用率檔失敗:" + ex.Message); return; }
        string gas, loc; List<string> notes; bool already;
        List<UsageEdit> edits = u.Plan(tool, bookFile.Rows, dt.HasValue ? dt.Value : DateTime.Today, odd, out gas, out loc, out notes, out already);
        if (!already && !dt.HasValue) { SetStatus(false, "請在「排點日期」欄輸入日期 (例 2026/12/07)。"); return; }
        if (edits.Count == 0)
        {
            SetStatus(false, "沒有可寫入的內容。" + string.Join(";", notes.ToArray()));
            return;
        }
        StringBuilder sb = new StringBuilder();
        sb.AppendLine("機台 " + tool + (already ? ",使用率已有這台機台,沿用舊的排點日期" : ",排點日期 " + dt.Value.ToString("yyyy/MM/dd")) + (odd.HasValue ? ",ODD " + odd.Value.ToString("yyyy/MM/dd") : ",(沒有 ODD,說明用排點日期的年月)"));
        sb.AppendLine();
        foreach (UsageEdit e in edits)
        {
            if (e.Kind == "add") sb.AppendLine("「" + e.Sheet + "」" + e.Cell + " " + e.Label + ":" + e.Old + " → " + e.New);
            else sb.AppendLine("「" + e.Sheet + "」" + e.Cell + " " + e.Label + ":" + e.New.Replace("\n", " / "));
        }
        if (notes.Count > 0) { sb.AppendLine(); sb.AppendLine("未寫入/注意:"); foreach (string n in notes) sb.AppendLine(" • " + n); }
        // 取消排點的氣體:TUMs 表單 SG 分頁裡同氣體、已填 Take_Off_No 的列要清除
        Dictionary<int, string> clr = new Dictionary<int, string>(); List<string> clrTxt = new List<string>();
        if (u.RemovedGases.Count > 0 && form != null && (form.Tool.Length == 0 || K(form.Tool) == K(tool)))
            foreach (FormRow fr in form.Rows)
            {
                if (fr.TakeOff.Length == 0) continue;
                foreach (string rg in u.RemovedGases) if (GasEq(fr.Gas, rg)) { clr[fr.Row] = ""; clrTxt.Add("第 " + fr.Row + " 列 " + fr.TpocShort + " " + fr.Gas + " (" + fr.TakeOff + ")"); break; }
            }
        if (clr.Count > 0)
        {
            sb.AppendLine(); sb.AppendLine("取消排點:TUMs 表單「" + form.FileName + "」SG 分頁的 Take_Off_No 會清除 " + clr.Count + " 列:");
            int shownC = 0; foreach (string ct in clrTxt) { if (shownC++ >= 10) { sb.AppendLine(" • …"); break; } sb.AppendLine(" • " + ct); }
        }
        else if (u.RemovedGases.Count > 0) { sb.AppendLine(); sb.AppendLine("取消排點的氣體 " + string.Join("、", u.RemovedGases.ToArray()) + ":" + (form == null ? "尚未匯入 TUMs 表單,沒有清除任何 port。" : "TUMs 表單裡沒有已填 Take_Off_No 的同氣體列。")); }
        sb.AppendLine();
        sb.AppendLine("會直接覆蓋原檔 (不留備份),確定寫入?");
        if (MessageBox.Show(this, sb.ToString(), "寫入使用率", MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK) { SetStatus(true, "已取消。"); return; }
        try { u.Save(edits); }
        catch (System.IO.IOException ex) { SetStatus(false, "寫入失敗,檔案可能在 Excel 開著,請先關閉再試:" + ex.Message); return; }
        usageFile = UsageFile.Load(u.Path);
        string clrMsg = "";
        if (clr.Count > 0)
        {
            string cerr = WriteTakeOff(clr);
            if (cerr.Length == 0)
            {
                foreach (FormRow fr in form.Rows) if (clr.ContainsKey(fr.Row)) fr.TakeOff = "";
                RunFormCompare(); clrMsg = "TUMs 表單已清除 " + clr.Count + " 列 Take_Off_No。";
            }
            else clrMsg = "TUMs 表單清除失敗:" + cerr;
        }
        int adds = 0; foreach (UsageEdit e in edits) if (e.Kind == "add") adds++;
        lblUsage.Text = "已寫入:變更說明 1 列、已使用 " + adds + " 格" + (notes.Count > 0 ? ";" + notes.Count + " 項未寫" : "");
        SetStatus(notes.Count == 0, "已寫入使用率檔 " + u.FileName + ":變更說明新增 " + tool + ",「已使用」更新 " + adds + " 格。" + clrMsg + (notes.Count > 0 ? "\n未寫:" + string.Join(";", notes.ToArray()) : ""));
    }

    // 把 Take_Off_No 寫進 TUMs 表單 SG 分頁 (表單開在 Excel 就直接寫並存檔,否則改檔案);回傳錯誤訊息,空字串 = 成功
    string WriteTakeOff(Dictionary<int, string> vals)
    {
        try { SgForm.WriteCells(form.Path, "SG", form.TakeCol, vals); return ""; }
        catch (Exception ex) { return ex.Message + "(檔案若被其他程式鎖住,請先關閉再試)"; }
    }

    static string K(string s) { return Regex.Replace(s ?? "", "[^A-Za-z0-9]", "").ToUpperInvariant(); }

    void ImportForm(string path)
    {
        if (path == null)
        {
            using (OpenFileDialog dlg = new OpenFileDialog { Filter = "客戶表單 (*.xlsx;*.xlsm)|*.xlsx;*.xlsm", Title = "選擇表單" })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                path = dlg.FileName;
            }
        }
        SgForm f;
        try { f = SgForm.Load(path); }
        catch (Exception ex) { SetStatus(false, "讀取表單失敗:" + ex.Message); return; }
        form = f;
        formCard.FileName = f.FileName; formCard.Invalidate();
        if (topTums != null) { topTums.FileName = f.FileName; topTums.Invalidate(); }
        if (tabs.SelectedIndex != 0) tabs.SelectedIndex = 1;
        RunFormCompare();
    }

    void ImportBook(string path)
    {
        if (path == null)
        {
            using (OpenFileDialog dlg = new OpenFileDialog { Filter = "Book (*.xlsx;*.xlsm)|*.xlsx;*.xlsm", Title = "選擇 TAKE OFF BOOK" })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                path = dlg.FileName;
            }
        }
        SetStatus(true, "讀取 Book 中,請稍候…");
        Application.DoEvents();
        BookFile b;
        try { b = BookFile.Load(path); }
        catch (Exception ex) { SetStatus(false, "讀取 Book 失敗:" + ex.Message); return; }
        bookFile = b;
        OfflineBook.Path = b.Path; OfflineBook.Sheet = b.Sheet; OfflineBook.Reset(); UpdateOpenBtn();
        SetBookCards(b.FileName);
        if (tabs.SelectedIndex == 2)       // 在「更新資訊」頁拖入的 Book:留在這一頁,和已供氣機台比對
        {
            if (supplyFile != null) RunSupplyCompare();
            else SetStatus(true, "已讀取 Book「" + b.Sheet + "」" + b.Rows.Count + " 個點位。請再拖入已供氣機台。");
            return;
        }
        bool onMain = tabs.SelectedIndex == 0;       // 在主頁拖入:留在主頁
        if (!onMain) tabs.SelectedIndex = 1;
        if (OfflineBook.Active) { try { ReloadLists(); } catch (Exception) { } }
        if (onMain && pdf != null && pdfPath != null) { ImportPdf(pdfPath); return; }       // 先拖了 TUMs:Book 讀入後重新套用 TUMs 資訊並自動篩選
        if (onMain) { SetStatus(true, "已讀取 Book「" + b.Sheet + "」" + b.Rows.Count + " 個點位。可以篩選了。"); return; }
        if (form != null) RunFormCompare();
        else SetStatus(true, "已讀取 Book「" + b.Sheet + "」" + b.Rows.Count + " 個點位。請再拖入表單。");
    }

    // 拖入的 xlsx:有 SG、BG 分頁的是表單,其餘當作 Book
    void ImportXlsx(string path)
    {
        bool isForm;
        try { isForm = BookFile.LooksLikeForm(path); }
        catch (Exception ex) { SetStatus(false, "讀取檔案失敗:" + ex.Message); return; }
        bool isUsage = false;
        if (!isForm) { try { isUsage = UsageFile.LooksLikeUsage(path); } catch (Exception) { } }
        bool isSupply = false;
        if (!isForm && !isUsage) { try { isSupply = SupplyFile.LooksLike(path); } catch (Exception) { } }
        if (isForm) ImportPdf(path);          // 單線圖頁:TUMs xlsx 就是單線圖的辨識來源
        else if (isForm) ImportForm(path); else if (isUsage) ImportUsage(path); else if (isSupply) ImportSupply(path); else ImportBook(path);
    }

    static bool GasEq(string a, string b)
    {
        string ka = K(PdfDrawing.GasAlias(a)), kb = K(PdfDrawing.GasAlias(b));
        if (ka.Length == 0 || kb.Length == 0) return false;
        if (GasBaseEq(a, b)) return true;
        return ka == kb || (ka.Length >= 2 && kb.Length >= 2 && (ka.Contains(kb) || kb.Contains(ka)));
    }

    static bool NumNear(double a, double b)
    {
        if (double.IsNaN(a) || double.IsNaN(b)) return true;
        return Math.Abs(a - b) <= Math.Max(0.02, Math.Abs(b) * 0.02);
    }

    static double ParseD(string s)
    { double v; return double.TryParse((s ?? "").Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out v) ? v : double.NaN; }

    void RunFormCompare()
    {
        if (form == null) return;
        cmp.Clear();
        lvForm.Items.Clear();
        string tool = form.Tool.Length > 0 ? form.Tool : (pdf != null ? pdf.Tool : "");

        // Book 裡這台機台的點位:Source /Tool Code = 機台;表單的 Gas_Category 對 GAS Name
        List<BookRow> book = new List<BookRow>();
        string bookNote = "";
        if (bookFile == null) bookNote = "(尚未拖入 Book)";
        else
        {
            foreach (BookRow br in bookFile.Rows) if (tool.Length > 0 && K(br.Tool) == K(tool)) book.Add(br);
            if (book.Count == 0) bookNote = "(Book 裡沒有機台「" + tool + "」的點位)";
        }
        HashSet<int> usedBook = new HashSet<int>();

        List<PdfGroup> groups = pdf != null ? pdf.Groups : new List<PdfGroup>();
        List<PdfGroup> used = new List<PdfGroup>();
        foreach (FormRow f in form.Rows)
        {
            CmpRow c = new CmpRow(); c.F = f;
            PdfGroup g = null;
            string tk = K(f.TpocShort);
            if (tk.Length > 0)
                foreach (PdfGroup x in groups) if (!used.Contains(x) && K(x.ChamberId).Length > 0 && K(x.ChamberId).Contains(tk)) { g = x; break; }
            bool byGas = false;
            if (g == null)
            {
                bool tpocExists = false;
                foreach (PdfGroup x in groups) if (tk.Length > 0 && K(x.ChamberId).Contains(tk)) tpocExists = true;
                if (!tpocExists)
                    foreach (PdfGroup x in groups) if (!used.Contains(x) && GasEq(x.Gas, f.Gas)) { g = x; byGas = true; break; }
            }
            c.G = g;

            // Take_Off_No:Book 裡同機台、GAS Name 相同的點位;有好幾筆時,用 Tool Chamber / 壓力 / 流量 對表單挑最像的;沒有就用單線圖上的氣源點代碼
            int pick = -1, bestScore = -1;
            for (int pass = 0; pass < 2 && pick < 0; pass++)
                for (int i = 0; i < book.Count; i++)
                {
                    if (usedBook.Contains(i)) continue;
                    bool same = pass == 0 ? K(PdfDrawing.GasAlias(book[i].Gas)) == K(PdfDrawing.GasAlias(f.Gas)) : GasEq(book[i].Gas, f.Gas);
                    if (!same) continue;
                    int sc = 0;
                    if (!double.IsNaN(f.P) && book[i].Pressure.Length > 0 && NumNear(f.P, ParseD(book[i].Pressure))) sc += 2;
                    if (!double.IsNaN(f.F) && book[i].Flow.Length > 0 && NumNear(f.F, ParseD(book[i].Flow))) sc += 2;
                    string bc = K(book[i].Chamber), fc = K(g != null && g.Chamber.Length > 0 ? g.Chamber : f.Component);
                    if (bc.Length > 0 && fc.Length > 0 && (bc.Contains(fc) || fc.Contains(bc))) sc += 1;
                    if (sc > bestScore) { bestScore = sc; pick = i; }
                }
            string takeSrc = "";
            BookRow pickRow = null;
            if (pick >= 0) { usedBook.Add(pick); pickRow = book[pick]; c.TakeNew = pickRow.Combined; takeSrc = "Book 第 " + pickRow.Row + " 列"; }
            else if (g != null && g.Code.Length > 0) { c.TakeNew = g.Code; takeSrc = "單線圖氣源點"; }

            StringBuilder d = new StringBuilder();
            d.AppendLine("TPOC " + f.TpocShort + "    氣體 表單:" + f.Gas + (g != null ? " / 圖:" + g.Gas : ""));
            bool diagOk = true;
            if (pdf == null) { c.Status = "缺圖"; diagOk = false; d.AppendLine("尚未匯入單線圖 (TUMs xlsx),無法對比紅框位置。"); }
            else if (g == null) { c.Status = "圖上無"; diagOk = false; d.AppendLine("單線圖上找不到這個 TPOC (紅框位置) / 氣體。"); }
            else
            {
                used.Add(g);
                string chF = (f.Component + (f.Unit.Length > 0 ? " " + f.Unit : "")).Trim();
                bool gasOk = GasEq(f.Gas, g.Gas);
                bool pOk = NumNear(f.P, ParseD(g.Pressure)), fOk = NumNear(f.F, ParseD(g.Flow));
                string cf = K(f.Component), cg = K(g.Chamber);
                bool chOk = cg.Length == 0 || cf.Length == 0 || cg.Contains(cf) || cf.Contains(cg);
                if (byGas) d.AppendLine("(單線圖上沒有這個 TPOC,改依氣體對應)");
                d.AppendLine("Chamber 表單:" + chF + " / 圖:" + (g.Chamber.Length > 0 ? g.Chamber : "(無)") + (chOk ? "" : "  ← 不同"));
                d.AppendLine("壓力 表單:" + f.Pressure + " / 圖:" + g.Pressure + " kg/cm2" + (pOk ? "" : "  ← 不同"));
                d.AppendLine("流量 表單:" + f.Flow + " / 圖:" + g.Flow + " LPM" + (fOk ? "" : "  ← 不同"));
                c.Status = !gasOk ? "氣體不同" : (!pOk || !fOk) ? "數值不同" : !chOk ? "腔體" : "相符";
            }
            if (pickRow != null)
            {
                bool bp = pickRow.Pressure.Length == 0 || NumNear(f.P, ParseD(pickRow.Pressure)), bfl = pickRow.Flow.Length == 0 || NumNear(f.F, ParseD(pickRow.Flow));
                d.AppendLine("Book 填入資料:Tool Chamber " + (pickRow.Chamber.Length > 0 ? pickRow.Chamber : "(空)") + " / 壓力 " + (pickRow.Pressure.Length > 0 ? pickRow.Pressure : "(空)") + (bp ? "" : " ← 與表單不同")
                    + " / 流量 " + (pickRow.Flow.Length > 0 ? pickRow.Flow : "(空)") + (bfl ? "" : " ← 與表單不同"));
            }
            if (c.TakeNew.Length > 0)
                d.AppendLine("Take_Off_No:" + (f.TakeOff.Length > 0 ? "現有 " + f.TakeOff + " → " : "") + "將寫入 " + c.TakeNew + "(" + takeSrc + ")");
            else
            {
                d.AppendLine("Take_Off_No:找不到可寫入的點位 " + bookNote + (bookFile != null && book.Count > 0 ? "(Book 裡這台機台沒有 " + f.Gas + " 的點位)" : "") + (g != null && g.Code.Length == 0 ? "(單線圖上這條是待排點,沒有氣源點代碼;請先在 Book 排好 " + f.Gas + " 的點位並填上機台)" : ""));
                if (diagOk) c.Status = "點位無";
            }
            c.Writable = c.TakeNew.Length > 0;
            c.Detail = d.ToString().Trim();
            cmp.Add(c);
        }
        foreach (PdfGroup x in groups)
            if (!used.Contains(x))
            {
                CmpRow c = new CmpRow(); c.G = x; c.Status = "表單無";
                c.Detail = "單線圖有、表單沒有:" + x.Gas + " " + x.ChamberId + "  壓力 " + x.Pressure + " / 流量 " + x.Flow;
                cmp.Add(c);
            }
        int ok = 0, bad = 0, wr = 0;
        foreach (CmpRow c in cmp)
        {
            string tp = c.F != null ? c.F.TpocShort : c.G.ChamberId;
            string gas = c.F != null ? c.F.Gas : c.G.Gas;
            string pf;
            if (c.F != null && c.G != null)
            {
                string pr = NumNear(c.F.P, ParseD(c.G.Pressure)) ? c.F.Pressure : c.F.Pressure + "→" + c.G.Pressure;
                string fl = NumNear(c.F.F, ParseD(c.G.Flow)) ? c.F.Flow : c.F.Flow + "→" + c.G.Flow;
                pf = pr + "/" + fl;
            }
            else pf = c.G != null ? c.G.PF : c.F.Pressure + "/" + c.F.Flow;
            string take = c.TakeNew.Length > 0 ? c.TakeNew : (c.F != null ? "—" : "");
            ListViewItem it = new ListViewItem(new string[] { c.Status, tp, gas, take, pf });
            it.ForeColor = c.Status == "相符" ? Ui.Teal : (c.Status == "腔體" || c.Status == "點位無") ? Color.FromArgb(0xB0, 0x7A, 0x20) : Ui.Err;
            it.Tag = c;
            lvForm.Items.Add(it);
            if (c.Status == "相符" || c.Status == "腔體") ok++; else bad++;
            if (c.Writable) wr++;
        }
        string info = form.FileName + "\n機台:" + (form.Tool.Length > 0 ? form.Tool : "(讀不到)") + (pdf != null && pdf.Tool.Length > 0 ? "    單線圖:" + pdf.Tool : "")
            + (bookFile != null ? "\nBook:" + bookFile.FileName + " (" + bookFile.Rows.Count + " 點位,此機台 " + book.Count + " 個)" : "\nBook:尚未拖入")
            + "\n表單 SG " + form.Rows.Count + " 筆,單線圖 " + groups.Count + " 組;一致 " + ok + "、有差異 " + bad + ";可寫入 Take_Off_No " + wr + " 筆";
        if (pdf != null && form.Tool.Length > 0 && pdf.Tool.Length > 0 && K(form.Tool) != K(pdf.Tool)) info += "\n注意:表單機台和單線圖機台不同!";
        lblFormInfo.Text = info;
        lblFormDetail.Text = "";
        SetStatus(bad == 0 && pdf != null, pdf == null ? "已讀取表單 SG " + form.Rows.Count + " 筆;請再匯入單線圖才能對比。" : "對比完成:一致 " + ok + "、有差異 " + bad + ",可寫入 " + wr + " 筆。" + (bookNote.Length > 0 ? bookNote : ""));
    }

    void ShowFormDetail()
    {
        if (lvForm.SelectedItems.Count == 0) { lblFormDetail.Text = ""; return; }
        CmpRow c = lvForm.SelectedItems[0].Tag as CmpRow;
        lblFormDetail.Text = c != null ? c.Detail : "";
    }

    void WriteFormToExcel()
    {
        if (form == null) { SetStatus(false, "請先匯入表單。"); return; }
        List<CmpRow> todo = new List<CmpRow>();
        if (lvForm.SelectedItems.Count > 0)
        { foreach (ListViewItem it in lvForm.SelectedItems) { CmpRow c = it.Tag as CmpRow; if (c != null && c.Writable) todo.Add(c); } }
        else foreach (CmpRow c in cmp) if (c.Writable) todo.Add(c);
        if (todo.Count == 0)
        {
            Dictionary<string, int> cnt = new Dictionary<string, int>();
            foreach (CmpRow c in cmp) { int v; cnt.TryGetValue(c.Status, out v); cnt[c.Status] = v + 1; }
            StringBuilder sb = new StringBuilder();
            foreach (KeyValuePair<string, int> kv in cnt) sb.Append(kv.Key + " " + kv.Value + " 筆  ");
            string why = pdf == null ? "尚未匯入單線圖,請先到「單線圖」頁匯入。" : sb.ToString().Trim() + "。";
            SetStatus(false, "沒有可寫入的列 (Book 裡要有這台機台、同氣體的點位)。目前:" + why
                + (lvForm.SelectedItems.Count > 0 ? "你選的那列不可寫,請選別列或取消選取。" : ""));
            StringBuilder mb = new StringBuilder("沒有可以寫入 Take_Off_No 的列。\n\n" + why + "\n");
            int shown = 0;
            foreach (CmpRow c in cmp) { if (shown++ >= 8) break; mb.AppendLine((c.F != null ? c.F.TpocShort + " " + c.F.Gas : c.G.ChamberId + " " + c.G.Gas) + " → " + c.Status); }
            mb.AppendLine("\n狀態是「圖上無」代表單線圖上找不到同 TPOC 也找不到同氣體;請確認單線圖和表單是同一台機台。");
            MessageBox.Show(this, mb.ToString(), "無法寫入", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        Dictionary<int, string> vals = new Dictionary<int, string>();
        StringBuilder warn = new StringBuilder();
        foreach (CmpRow c in todo)
        {
            vals[c.F.Row] = c.TakeNew;
            if (c.F.TakeOff.Length > 0 && K(c.F.TakeOff) != K(c.TakeNew) && warn.Length < 800)
                warn.AppendLine("第 " + c.F.Row + " 列 " + c.F.TpocShort + ":" + c.F.TakeOff + " → " + c.TakeNew);
        }
        string msg = "將把單線圖的氣源點寫進表單「" + form.FileName + "」SG 分頁的 Take_Off_No 欄,共 " + vals.Count + " 列。"
            + (warn.Length > 0 ? "\n\n以下列原本已有不同內容,會被覆蓋:\n" + warn : "")
            + "\n\n會直接覆蓋原本的表單檔案 (不另存備份),無法復原。是否繼續?";
        if (MessageBox.Show(this, msg, "確認", MessageBoxButtons.YesNo, warn.Length > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Question) != DialogResult.Yes)
        { SetStatus(false, "已取消。"); return; }

        try { SgForm.WriteCells(form.Path, "SG", form.TakeCol, vals); }
        catch (Exception ex) { SetStatus(false, "寫入表單失敗:" + ex.Message + "(檔案若被 Excel 或其他程式開著,請先關閉再試)"); return; }
        foreach (CmpRow c in todo) c.F.TakeOff = c.TakeNew;
        RunFormCompare();
        SetStatus(true, "已寫入 " + vals.Count + " 列的 Take_Off_No"
            + ",已直接覆蓋原檔。");
    }

    // 多台同時篩選:輸入多個機台名稱 (或簡碼/別名),符合任一個就列出,清單依輸入順序排列
    void RunPointsFilter()
    {
        string raw = tbToolQ.Text;
        List<string> terms = SplitTerms(raw, false);
        if (terms.Count == 0) { SetStatus(false, "請輸入要篩選的值 (可輸入多台)。"); return; }
        int fi = cbField.SelectedIndex;
        bool exact = chkExact.Checked;

        SheetData sd = SheetData.Load(null);
        if (sd.LastRow <= sd.HR) { SetStatus(false, "標題列下方沒有資料。"); return; }
        int cField = sd.Need(PtsFieldHeaders[fi]);
        int cCode = sd.Need("VMB Code"), cStick = sd.FindStick();
        int cGas; bool hasGas = sd.Find("GAS Name", out cGas);

        // 找出符合的列;記下每一列對應的是第幾個輸入值。
        // 機台名稱本身有空白 (例如 SCOUT DX) 時整串當成一個名稱;一個都找不到時,才改以空白分隔成多台再找一次
        List<int> hitRows, hitTerm; int[] termCount; List<string> vals;
        MatchTerms(sd, cField, terms, exact, out hitRows, out hitTerm, out termCount, out vals);
        if (hitRows.Count == 0)
        {
            List<string> alt = SplitTerms(raw, true);
            if (alt.Count > terms.Count)
            {
                terms = alt;
                MatchTerms(sd, cField, terms, exact, out hitRows, out hitTerm, out termCount, out vals);
            }
        }

        // 在 Excel 套用篩選 (多個值一次篩選)
        List<KeyValuePair<int, string>> pc = new List<KeyValuePair<int, string>>();
        if (vals.Count == 0) pc.Add(new KeyValuePair<int, string>(cField, "=" + terms[0]));
        else if (vals.Count == 1) pc.Add(new KeyValuePair<int, string>(cField, "=" + vals[0]));
        else pc.Add(new KeyValuePair<int, string>(cField, string.Join("\u0001", vals.ToArray())));

        // 清單:依輸入的順序排列,同一台再依列號
        List<int> order = new List<int>();
        for (int i = 0; i < hitRows.Count; i++) order.Add(i);
        order.Sort(delegate (int a, int b)
        {
            int d = hitTerm[a].CompareTo(hitTerm[b]);
            return d != 0 ? d : hitRows[a].CompareTo(hitRows[b]);
        });
        lvPts.BeginUpdate();
        lvPts.Items.Clear();
        foreach (int i in order)
        {
            int r = hitRows[i];
            string code = sd.Cell(r, cCode), stick = sd.Cell(r, cStick);
            string combined = stick.Length > 0 ? code + "-" + stick : code;
            lvPts.Items.Add(new ListViewItem(new string[] { sd.Cell(r, cField), hasGas ? sd.Cell(r, cGas) : "", combined }));
        }
        lvPts.EndUpdate();
        CollectMailInfo(sd, hitRows, cField);

        string name = PtsFieldNames[fi];
        List<string> missing = new List<string>();
        for (int k = 0; k < terms.Count; k++) if (termCount[k] == 0) missing.Add(terms[k]);
        if (lvPts.Items.Count == 0)
        {
            lblPts.Text = "";
            SetStatus(false, "已套用篩選,但找不到" + name + (exact ? " =「" : " 包含「") + string.Join("、", terms.ToArray()) + "」的資料。");
            return;
        }
        int found = terms.Count - missing.Count;
        lblPts.Text = name + " " + found + "/" + terms.Count + " 項有資料,共 " + lvPts.Items.Count + " 筆點位";
        SetStatus(missing.Count == 0, "已篩選" + name + " " + terms.Count + " 項,共 " + lvPts.Items.Count + " 筆點位。"
            + (missing.Count > 0 ? "找不到:" + string.Join("、", missing.ToArray()) : ""));
    }

    // 把目前輸入的機台中,Supply Status 為「預排」的列改成「供氣中」
    void PtsToSupplying()
    {
        List<string> terms = SplitTerms(tbSupTools.Text, true);
        if (terms.Count == 0) { SetStatus(false, "請先輸入要改成供氣中的機台 (可多台)。"); return; }
        int fi = 0;
        bool exact = true;
        SheetData sd = SheetData.Load(null);
        if (sd.LastRow <= sd.HR) { SetStatus(false, "標題列下方沒有資料。"); return; }
        int cField = sd.Need(PtsFieldHeaders[fi]);
        int cSup = sd.Need("Supply Status");
        string supDate = tbSupDate.Text.Trim();
        int cSupDate = 0;
        if (supDate.Length > 0)
        {
            string nd = NormalizeDate(supDate);
            if (nd == null || !Regex.IsMatch(nd, @"^\d{4}/\d{1,2}/\d{1,2}$"))
            { SetStatus(false, "Supply Date 格式不正確,請輸入 6 碼年月日,例如 261011。"); return; }
            supDate = nd; tbSupDate.Text = nd;
            cSupDate = sd.Need("Supply Date");
        }
        List<int> hitRows, hitTerm; int[] termCount; List<string> vals;
        MatchTerms(sd, cField, terms, exact, out hitRows, out hitTerm, out termCount, out vals);
        if (hitRows.Count == 0) { SetStatus(false, "找不到" + PtsFieldNames[fi] + "符合的資料。"); return; }
        List<int> rows = new List<int>();
        foreach (int r in hitRows) if (Eq(Sq(sd.Cell(r, cSup)), Sq("預排"))) rows.Add(r);
        if (rows.Count == 0) { SetStatus(false, "符合的 " + hitRows.Count + " 筆中,沒有 Supply Status 為「預排」的列。"); return; }
        string msg = "將把 " + rows.Count + " 列的 Supply Status 由「預排」改成「供氣中」。\n機台:" + string.Join("、", terms.ToArray())
            + (supDate.Length > 0 ? "\nSupply Date 填入:" + supDate : "")
            + "\n\n此動作無法復原,建議先備份。是否繼續?";
        if (MessageBox.Show(this, msg, "確認", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
        { SetStatus(false, "已取消。"); return; }
        foreach (int r in rows)
        {
            WriteText(r, cSup, "供氣中");
            if (cSupDate > 0) WriteText(r, cSupDate, supDate);
        }
        if (CommitBook().Length > 0) return;
        SetStatus(true, "已把 " + rows.Count + " 列的 Supply Status 由「預排」改成「供氣中」" + (cSupDate > 0 ? ",Supply Date 填入 " + supDate : "") + "。");
    }

    void ClearPoints()
    {
        ClearFilter();
        lvPts.Items.Clear();
        lblPts.Text = "";
        SetStatus(true, "已清除篩選條件。");
    }


    void SetStatus(bool ok, string t)
    {
        status.ForeColor = ok ? Color.FromArgb(16, 124, 16) : Color.FromArgb(209, 52, 56);
        status.Text = t;
        RefreshSteps();
    }

    void Run(Action a)
    {
        try { a(); }
        catch (Exception e) { SetStatus(false, Xl.Msg(e)); }
    }

    // ===== 讀取資料並更新下拉選單 =====
    void ReloadLists()
    {
        SheetData sd = SheetData.Load(null);
        lastKey = SheetData.SheetKey();
        int cScada, cLoc, cArea, cGas, cSup;
        // 標題大小寫不拘;沒有的欄位就固定為「全部」(不篩選)
        bool hasScada = sd.Find("VMB Scada Status", out cScada), hasLoc = sd.Find("Tool Location", out cLoc);
        bool hasArea = sd.Find("VMB Area", out cArea), hasGas = sd.Find("GAS Name", out cGas);
        bool hasSup = sd.Find("Supply Status", out cSup);

        rebuilding = true;
        if (hasScada) { cbScada.Enabled = true; FillFromSheet(cbScada, sd, "VMB Scada Status"); } else AllOnly(cbScada);
        if (hasLoc) { cbLoc.Enabled = true; FillFromSheet(cbLoc, sd, "Tool Location"); } else AllOnly(cbLoc);
        avail = new List<string[]>();
        int cCodeR; bool hasCodeR = sd.Find("VMB Code", out cCodeR);
        for (int r = sd.HR + 1; r <= sd.LastRow; r++)
        {
            if (hasCodeR && sd.Cell(r, cCodeR).Length == 0) continue;      // 沒有氣源點代碼的列 (空白列) 不算
            if (IsForbiddenStick(sd.Cell(r, sd.FindStick()))) continue;    // 禁用的 Stick (VE、V0、V1) 不算
            if (hasSup && !IsEmptySupply(sd.Cell(r, cSup))) continue;
            avail.Add(new string[] {
                hasScada ? sd.Cell(r, cScada) : "", hasLoc ? sd.Cell(r, cLoc) : "",
                hasArea ? sd.Cell(r, cArea) : "", hasGas ? sd.Cell(r, cGas) : "" });
        }
        availHasArea = hasArea; availHasGas = hasGas;
        rebuilding = false;
        ResetStage1();
        if (hasSup) PopulateSupply(sd);
        SetStatus(true, "已讀取資料:標題在第 " + sd.HR + " 列,共 " + (sd.LastRow - sd.HR) + " 筆。1、2 可略過 (維持「全部」),但必須按「3. 先篩選一次」才能選 4、5。");
        AutoStage1();
    }

    // 回到「尚未先篩選」狀態:4、5 鎖住,要重新按 3
    // 離線讀 Book 時,1、2 選好 (或剛讀入 Book) 就自動先篩選一次,不用另外按鈕
    void AutoStage1()
    {
        if (rebuilding || stage1Busy || !OfflineBook.Active) return;
        stage1Busy = true;
        try { FilterStage1(); } catch (Exception) { }
        finally { stage1Busy = false; }
    }
    bool stage1Busy;

    void ResetStage1()
    {
        if (rebuilding) return;
        stage1Done = false;
        rebuilding = true;
        if (mcArea != null) mcArea.Reset("(尚未篩選)");
        if (fcGas != null) fcGas.Reset("(尚未篩選)");
        rebuilding = false;
    }

    static void AllOnly(ComboBox cb)
    {
        cb.Items.Clear();
        cb.Items.Add("(全部)");
        cb.SelectedIndex = 0;
        cb.Enabled = false;
    }

    static bool Eq(string a, string b) { return string.Equals(a, b, StringComparison.OrdinalIgnoreCase); }

    // 禁止使用的 VMBStick (不列入選項、不可填寫、不可當作移動的目標)
    static readonly string[] ForbiddenSticks = { "VE", "V0", "V1" };
    static bool IsForbiddenStick(string st)
    {
        string t = st.Trim();
        foreach (string f in ForbiddenSticks) if (string.Equals(t, f, StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    // Supply Status 沒有數值 (空白) 也視為「空」
    static bool IsEmptySupply(string st) { return st.Length == 0 || st == "空"; }
    // 篩選條件:「空」或空白 ("=" 在 Excel 多值篩選中代表空白儲存格)
    const string SupplyCrit = "空\u0001=";

    // 依 1、2 目前的選擇,即時更新 4. VMB Area 與 5. GAS Name 的選項
    void RebuildAreaGas()
    {
        if (rebuilding || mcArea == null) return;
        rebuilding = true;
        string sc = cbScada.SelectedIndex > 0 ? (string)cbScada.SelectedItem : null;
        string lo = cbLoc.SelectedIndex > 0 ? (string)cbLoc.SelectedItem : null;
        List<string> areas = new List<string>();
        foreach (string[] r in avail)
        {
            if (sc != null && !Eq(r[0], sc)) continue;
            if (lo != null && !Eq(r[1], lo)) continue;
            areas.Add(r[2]);
        }
        if (availHasArea) { mcArea.Enabled = true; mcArea.SetItems(Unique(areas)); }
        else mcArea.SetAllOnly();
        rebuilding = false;
        UpdateGasList();
    }

    void FillFromSheet(ComboBox cb, SheetData sd, string header)
    {
        int col = sd.Need(header);
        List<string> list = new List<string>();
        HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (int r = sd.HR + 1; r <= sd.LastRow; r++)
        {
            string t = sd.Cell(r, col);
            if (t.Length > 0 && seen.Add(t)) list.Add(t);
        }
        PopulateList(cb, list);
    }

    static void PopulateList(ComboBox cb, List<string> items)
    {
        string prev = cb.SelectedItem as string;
        items.Sort(StringComparer.CurrentCultureIgnoreCase);
        cb.Items.Clear();
        cb.Items.Add("(全部)");
        foreach (string t in items) cb.Items.Add(t);
        int idx = prev != null ? cb.Items.IndexOf(prev) : 0;
        cb.SelectedIndex = idx >= 0 ? idx : 0;
    }

    static List<string> Unique(IEnumerable<string> src)
    {
        List<string> list = new List<string>();
        HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string t in src) if (t.Length > 0 && seen.Add(t)) list.Add(t);
        return list;
    }

    // 診斷:為什麼輸入的 GAS Name 不在清單裡 (清單只列出 Supply Status 為「空」、且符合 1、2、4 選擇的點位)
    string DiagnoseGas(string typed)
    {
        SheetData sd = SheetData.Load(null);
        int cGas;
        if (!sd.Find("GAS Name", out cGas)) return "";
        int cSup, cScada, cLoc, cArea;
        bool hasSup = sd.Find("Supply Status", out cSup);
        bool hasScada = sd.Find("VMB Scada Status", out cScada), hasLoc = sd.Find("Tool Location", out cLoc);
        bool hasArea = sd.Find("VMB Area", out cArea);
        string sc = (hasScada && cbScada.SelectedIndex > 0) ? (string)cbScada.SelectedItem : null;
        string lo = (hasLoc && cbLoc.SelectedIndex > 0) ? (string)cbLoc.SelectedItem : null;
        List<string> areaSel = hasArea ? mcArea.Selected : new List<string>();
        string q = Sq(typed);

        int total = 0, isEmpty = 0, passSL = 0, passArea = 0, forbid = 0, noCode = 0;
        int cStk = sd.FindStick();
        int cCodeD; bool hasCodeD = sd.Find("VMB Code", out cCodeD);
        List<string> exScada = new List<string>(), exLoc = new List<string>(), exArea = new List<string>();
        Dictionary<string, int> status = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (int r = sd.HR + 1; r <= sd.LastRow; r++)
        {
            if (Sq(sd.Cell(r, cGas)).IndexOf(q, StringComparison.OrdinalIgnoreCase) < 0) continue;
            total++;
            string st = hasSup ? sd.Cell(r, cSup) : "";
            string key = st.Length == 0 ? "(空白,視為空)" : st;
            int n; status.TryGetValue(key, out n); status[key] = n + 1;
            if (hasSup && !IsEmptySupply(st)) continue;
            if (IsForbiddenStick(sd.Cell(r, cStk))) { forbid++; continue; }
            isEmpty++;
            if (hasCodeD && sd.Cell(r, cCodeD).Length == 0) { noCode++; continue; }
            if (sc != null && !Eq(sd.Cell(r, cScada), sc)) { if (!InList(exScada, sd.Cell(r, cScada))) exScada.Add(sd.Cell(r, cScada)); continue; }
            if (lo != null && !Eq(sd.Cell(r, cLoc), lo)) { if (!InList(exLoc, sd.Cell(r, cLoc))) exLoc.Add(sd.Cell(r, cLoc)); continue; }
            passSL++;
            if (areaSel.Count > 0 && !InList(areaSel, sd.Cell(r, cArea))) { if (!InList(exArea, sd.Cell(r, cArea))) exArea.Add(sd.Cell(r, cArea)); continue; }
            passArea++;
        }
        if (total == 0) return "工作表裡沒有 GAS Name 含「" + typed + "」的資料,請確認拼寫。";

        StringBuilder sb = new StringBuilder();
        sb.Append("工作表共有 ").Append(total).Append(" 筆含「").Append(typed).Append("」");
        if (hasSup)
        {
            List<string> parts = new List<string>();
            foreach (KeyValuePair<string, int> kv in status) parts.Add(kv.Key + " " + kv.Value);
            sb.Append(",Supply Status 分佈:").Append(string.Join("、", parts.ToArray()));
            sb.Append("。清單只列 Supply Status 為「空」的點位 (").Append(isEmpty).Append(" 筆)");
        }
        if (sc != null || lo != null) sb.Append(",再符合 1、2 的有 ").Append(passSL).Append(" 筆");
        if (areaSel.Count > 0) sb.Append(",再符合 4. VMB Area 的有 ").Append(passArea).Append(" 筆");
        if (noCode > 0) sb.Append(" (另有 ").Append(noCode).Append(" 筆沒有 VMB Code,不列入)");
        if (exScada.Count > 0) sb.Append(" 被 1. Scada Status 排除的值:").Append(string.Join("、", exScada.ToArray()));
        if (exLoc.Count > 0) sb.Append(" 被 2. Tool Location 排除的值:").Append(string.Join("、", exLoc.ToArray()));
        if (exArea.Count > 0) sb.Append(" 被 4. VMB Area 排除的值:").Append(string.Join("、", exArea.ToArray()));
        if (forbid > 0) sb.Append(" (另有 ").Append(forbid).Append(" 筆是禁用的 Stick:VE、V0、V1)");
        sb.Append("。");
        return sb.ToString();
    }

    // 氣體名稱去掉括號註記後比對:單線圖的 HF = Book 的 HF(5N)、2%H2/Ar = 2%H2/Ar(EUV);PH2 = AH2
    static string GasBase(string g)
    {
        string t = Regex.Replace(g ?? "", @"[\(\uff08][^\)\uff09]*[\)\uff09]", "");
        return K(PdfDrawing.GasAlias(t));
    }
    public static bool GasBaseEqPublic(string a, string b) { return GasBaseEq(a, b); }
    static bool GasBaseEq(string a, string b) { return string.Equals(a ?? "", b ?? "", StringComparison.OrdinalIgnoreCase) || (GasBase(a).Length > 0 && GasBase(a) == GasBase(b)); }
    bool PdfHasGas(string bookGas)
    {
        if (pdfGases == null) return true;
        foreach (string g in pdfGases) if (GasBaseEq(g, bookGas)) return true;
        return false;
    }

    static bool InList(List<string> list, string v)
    {
        foreach (string x in list) if (Eq(x, v)) return true;
        return false;
    }

    void UpdateGasList()
    {
        if (fcGas == null) return;
        if (!availHasGas) { fcGas.SetAllOnly(); return; }
        string sc = cbScada.SelectedIndex > 0 ? (string)cbScada.SelectedItem : null;
        string lo = cbLoc.SelectedIndex > 0 ? (string)cbLoc.SelectedItem : null;
        List<string> areaSel = mcArea.Selected;
        List<string> gases = new List<string>();
        foreach (string[] r in avail)
        {
            if (sc != null && !Eq(r[0], sc)) continue;
            if (lo != null && !Eq(r[1], lo)) continue;
            if (areaSel.Count > 0 && !InList(areaSel, r[2])) continue;
            if (pdfGases != null && !PdfHasGas(r[3])) continue;      // 匯入單線圖後,只能選單線圖上有的氣體
            gases.Add(r[3]);
        }
        fcGas.Cb.Enabled = true;
        fcGas.SetItems(Unique(gases));
    }

    // ===== 柱位與 VMB Code 的距離 =====
    // 柱位 -> 數字+字母。
    //  6/t    -> 60t   (斜線格式:柱號 x 10)
    //  6.5/f  -> 65f   (支援小數:f 柱介於 60 和 70 之間,所以是 65)
    //  (65f0)、65f0、65f -> 65f (已是換算後的格式,括號與後面多的數字忽略)
    static bool ParsePos(string s, out int num, out char let)
    {
        num = 0; let = 'a';
        s = s.Replace("(", "").Replace(")", "").Replace("\uFF08", "").Replace("\uFF09", "").Trim();
        Match m = Regex.Match(s, @"^(\d+(?:\.\d+)?)\s*/\s*([A-Za-z])$");
        if (m.Success)
        {
            double d = double.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
            num = (int)Math.Round(d * 10, MidpointRounding.AwayFromZero);
            let = char.ToLowerInvariant(m.Groups[2].Value[0]);
            return true;
        }
        m = Regex.Match(s, @"^(\d+)\s*([A-Za-z])\d*$");
        if (m.Success)
        {
            num = int.Parse(m.Groups[1].Value);
            let = char.ToLowerInvariant(m.Groups[2].Value[0]);
            return true;
        }
        return false;
    }

    // 管線長度:差值 + 12~16,取 4 的倍數 (管材一支 4 米)。
    // 範圍內有兩個選擇時 (差值剛好是 4 的倍數),取離 +15 最近的,也就是 +16。
    static int PipeLen(int dist)
    {
        for (int add = 16; add >= 12; add--)
            if ((dist + add) % 4 == 0) return dist + add;
        return dist + 16;
    }

    // 氣源點代碼 -> 數字+字母。
    //  閥箱格式:VB0316BB_40s0 -> 40s;A3VB0602AA 90f0 (空白分隔) -> 90f
    //  單獨氣源點:A3-2-C4F8-L20-210m0-02-03 -> 210m
    //  單獨氣源點 (只看英文):A2-SF6-L40-p-01-27 -> 只有字母 p,不看數字 (noNum = true)
    static bool ParseCodeEx(string code, out int num, out char let, out bool single, out bool noNum)
    {
        num = 0; let = 'a'; single = false; noNum = false;
        code = code.Trim();
        Match pm = Regex.Match(code, @"[\(\uff08]\s*(\d+)\s*([A-Za-z])\d*\s*[\)\uff09]\s*$");     // 括號寫法:A1-C4F8-L40-m.5-01-13(85m0) -> 85m (= 85/M)
        if (pm.Success)
        {
            num = int.Parse(pm.Groups[1].Value);
            let = char.ToLowerInvariant(pm.Groups[2].Value[0]);
            single = Regex.IsMatch(code.Substring(0, pm.Index), @"-");
            return true;
        }
        int u = code.LastIndexOfAny(new char[] { '_', ' ', '\u3000' });      // 底線或空白都可分隔,例:VB0316BB_40s0、A3VB0602AA 90f0
        if (u >= 0)
        {
            Match m = Regex.Match(code.Substring(u + 1), @"^\s*(\d+)\s*([A-Za-z])");
            if (m.Success)
            {
                num = int.Parse(m.Groups[1].Value);
                let = char.ToLowerInvariant(m.Groups[2].Value[0]);
                return true;
            }
        }
        string[] segs = code.Split(new char[] { '-' });
        foreach (string seg in segs)
        {
            Match m2 = Regex.Match(seg.Trim(), @"^(\d+)([A-Za-z])\d*$");
            if (m2.Success)
            {
                num = int.Parse(m2.Groups[1].Value);
                let = char.ToLowerInvariant(m2.Groups[2].Value[0]);
                single = true;
                return true;
            }
        }
        Match mv = Regex.Match(code, @"[_ \u3000](\d+)([A-Za-z])\d*(?![0-9A-Za-z])");       // 閥箱後面還有別的字:A3VB0553AAA_60i5-S10 CH-A2、A3VB2173AAA_110e0(備註) -> 110e
        if (mv.Success && Regex.IsMatch(code, @"VB", RegexOptions.IgnoreCase))
        {
            num = int.Parse(mv.Groups[1].Value);
            let = char.ToLowerInvariant(mv.Groups[2].Value[0]);
            return true;
        }
        foreach (string seg in segs)
        {
            Match m3 = Regex.Match(seg.Trim(), @"^([A-Za-z])$");
            if (m3.Success)
            {
                let = char.ToLowerInvariant(m3.Groups[1].Value[0]);
                single = true;
                noNum = true;
                return true;
            }
        }
        return false;
    }

    public static bool ParseCodeExPub(string c, out int n, out char l, out bool s, out bool nn) { return ParseCodeEx(c, out n, out l, out s, out nn); }
    static bool ParseCode(string code, out int num, out char let)
    { bool s, nn; return ParseCodeEx(code, out num, out let, out s, out nn); }

    // 柱位字母序列中要跳過的字母 (目前不跳過任何字母:q 與 r 相差 1,p 與 r 相差 2)
    const string SkipLetters = "";

    static int LetterIdx(char c)
    {
        int idx = 0;
        for (char ch = 'a'; ch < c; ch++) if (SkipLetters.IndexOf(ch) < 0) idx++;
        return idx;
    }

    static int LetterGap(char a, char b) { return Math.Abs(LetterIdx(a) - LetterIdx(b)); }

    // 柱位 (pn, pl) 與代碼的差值 = 數字差 + 字母差 x 10 (只看英文的代碼不算數字差)
    static bool CodeDist(string code, int pn, char pl, bool hasPos, out int dist, out bool single)
    {
        dist = -1;
        int cn; char cl; bool noNum;
        if (!ParseCodeEx(code, out cn, out cl, out single, out noNum)) return false;
        if (hasPos) dist = (noNum ? 0 : Math.Abs(pn - cn)) + 10 * LetterGap(pl, cl);
        return true;
    }

    void AddCrit(List<KeyValuePair<int, string>> crit, int col, ComboBox cb)
    {
        if (cb.SelectedIndex > 0) crit.Add(new KeyValuePair<int, string>(col, (string)cb.SelectedItem));
    }

    static bool Match1(SheetData sd, int r, List<KeyValuePair<int, string>> crit)
    {
        foreach (KeyValuePair<int, string> kv in crit)
        {
            string cell = sd.Cell(r, kv.Key);
            if (kv.Value.IndexOf('\u0001') >= 0)      // 多個值:符合其中任一個即可
            {
                bool any = false;
                foreach (string v in kv.Value.Split(new char[] { '\u0001' })) if (v == "=" ? cell.Length == 0 : Eq(cell, v)) { any = true; break; }
                if (!any) return false;
            }
            else if (!Eq(cell, kv.Value)) return false;
        }
        return true;
    }

    void ApplyExcelFilter(SheetData sd, List<KeyValuePair<int, string>> crit) { }       // 篩選只在程式裡計算,不動 Excel

    // ===== VMBStick (決定要填在哪一列):可手動打字篩選 =====
    const int StickMaxShow = 300;
    bool stickBusy;

    // 依輸入的文字重建下拉清單 (文字出現在項目中就列出;最多 StickMaxShow 筆)
    void FillStickItems(string filter)
    {
        bool prevSuppress = suppressSelect;
        suppressSelect = true;
        cbStick.BeginUpdate();
        cbStick.Items.Clear();
        int n = 0;
        foreach (Cand c in pool)
        {
            if (filter.Length > 0 && c.Label().IndexOf(filter, StringComparison.OrdinalIgnoreCase) < 0
                && Combined(c).IndexOf(filter, StringComparison.OrdinalIgnoreCase) < 0) continue;
            cbStick.Items.Add(c);
            if (++n >= StickMaxShow) break;
        }
        cbStick.EndUpdate();
        suppressSelect = prevSuppress;
    }

    void StickTyped()
    {
        if (stickBusy) return;
        stickBusy = true;
        string t = cbStick.Text;
        int sel = cbStick.SelectionStart;
        FillStickItems(t.Trim());
        cbStick.Text = t;
        cbStick.SelectionStart = sel;
        cbStick.SelectionLength = 0;
        cbStick.DroppedDown = cbStick.Items.Count > 0;
        Cursor.Current = Cursors.Default;
        stickBusy = false;
        UpdatePipePreview();
    }

    // 程式指定選取某一個 Stick (清單被篩選過時,先還原完整清單)
    void SelectStick(Cand c)
    {
        stickBusy = true;
        bool prevSuppress = suppressSelect;
        suppressSelect = true;
        FillStickItems("");
        if (!cbStick.Items.Contains(c)) cbStick.Items.Insert(0, c);
        cbStick.SelectedItem = c;
        suppressSelect = prevSuppress;
        stickBusy = false;
    }

    // 目前選定的 Stick:從清單選的,或打字後只剩唯一符合的項目
    Cand CurrentStick()
    {
        Cand c = cbStick.SelectedItem as Cand;
        if (c != null) return c;
        string t = cbStick.Text.Trim();
        if (t.Length == 0) return null;
        Cand only = null;
        int count = 0;
        foreach (Cand x in pool)
        {
            if (string.Equals(x.Label(), t, StringComparison.OrdinalIgnoreCase) || string.Equals(Combined(x), t, StringComparison.OrdinalIgnoreCase)) return x;
            if (x.Label().IndexOf(t, StringComparison.OrdinalIgnoreCase) >= 0 || Combined(x).IndexOf(t, StringComparison.OrdinalIgnoreCase) >= 0) { only = x; count++; }
        }
        return count == 1 ? only : null;
    }

    // 離開欄位時:只剩唯一符合的項目就自動選定
    static string Combined(Cand c) { return c.Stick.Length > 0 ? c.Code + "-" + c.Stick : c.Code; }

    // 直接輸入「VMB Code-VMBStick」(例:VB0111AAA_50s0-S5) 時,到工作表找出那一列 (不必先篩選)。
    // 找到唯一的一列就選定它 (並跳到該列);找不到或有多列相同時,在狀態列說明。
    bool TryResolveTyped()
    {
        if (cbStick.SelectedItem != null) return true;
        string t = cbStick.Text.Trim();
        if (t.Length == 0) return false;
        if (CurrentStick() != null) return true;     // 清單裡已能唯一對應

        SheetData sd = SheetData.Load(null);
        int cCode = sd.Need("VMB Code"), cStick = sd.FindStick();
        string tq = Sq(t);
        List<int> hits = new List<int>();
        for (int r = sd.HR + 1; r <= sd.LastRow; r++)
        {
            string code = sd.Cell(r, cCode);
            if (code.Length == 0) continue;
            string stick = sd.Cell(r, cStick);
            string comb = stick.Length > 0 ? code + "-" + stick : code;
            if (Eq(Sq(comb), tq)) hits.Add(r);
        }
        if (hits.Count == 0)
        {
            SetStatus(false, "在工作表找不到「" + t + "」。可輸入 VMB Code-VMBStick (例如 VB0111AAA_50s0-S5),或打字篩選後從清單選擇。");
            return false;
        }
        if (hits.Count > 1)
        {
            StringBuilder rs = new StringBuilder();
            for (int i = 0; i < Math.Min(5, hits.Count); i++) { if (i > 0) rs.Append("、"); rs.Append(hits[i]); }
            SetStatus(false, "「" + t + "」在工作表有 " + hits.Count + " 列 (第 " + rs + (hits.Count > 5 ? " … " : " ") + "列),請改從清單選擇。");
            return false;
        }

        int row = hits[0];
        Cand c = new Cand();
        c.Row = row; c.Code = sd.Cell(row, cCode); c.Stick = sd.Cell(row, cStick);
        { int cT0; c.Tool = sd.Find("Source /Tool Code", out cT0) ? sd.Cell(row, cT0).Trim() : ""; }
        FillMeta(c, sd, row);
        if (IsForbiddenStick(c.Stick)) { SetStatus(false, "VMBStick「" + c.Stick + "」禁止使用 (VE、V0、V1)。"); return false; }

        // 差值:用篩選頁輸入的柱位;沒填就用這一頁的「機台柱位」
        int dd; bool sg;
        bool parsed = CodeDist(c.Code, 0, 'a', false, out dd, out sg);
        c.Single = parsed && sg;
        c.NoPos = !parsed;
        string posText = tbPos.Text.Trim().Length > 0 ? tbPos.Text.Trim() : fb[3].Text.Trim();
        int pn; char pl;
        if (parsed && ParsePos(posText, out pn, out pl) && CodeDist(c.Code, pn, pl, true, out dd, out sg)) c.Dist = dd;

        pool.Insert(0, c);
        lastStickCol = cStick > 0 ? cStick : cCode;
        SelectStick(c);
        UpdatePipePreview();
        try { GoToStick(c); } catch (Exception) { }
        SetStatus(true, "已選定「" + t + "」(第 " + row + " 列)" + (c.Dist >= 0 ? ",差值 " + c.Dist : "") + "。");
        return true;
    }

    void StickLeave()
    {
        if (stickBusy || cbStick.SelectedItem != null) return;
        Cand c = CurrentStick();
        if (c != null) { SelectStick(c); UpdatePipePreview(); return; }
        if (cbStick.Text.Trim().Length > 0) Run(delegate { TryResolveTyped(); });
    }


    // 把同一個 VMB Code 的點位歸成一個閥箱 (總點數、已用點數取自整張表)
    static void GroupRows(SheetData sd, List<Cand> rows, int cCode, bool hasSup, int cSupply)
    {
        Dictionary<string, int[]> stat = new Dictionary<string, int[]>(StringComparer.OrdinalIgnoreCase);
        for (int r = sd.HR + 1; r <= sd.LastRow; r++)
        {
            string code = sd.Cell(r, cCode);
            if (code.Length == 0) continue;
            int[] st;
            if (!stat.TryGetValue(code, out st)) { st = new int[2]; stat[code] = st; }
            st[0]++;
            if (hasSup) { string sup = sd.Cell(r, cSupply); if (sup.Length > 0 && sup != "空") st[1]++; }
        }
        Dictionary<string, Group> gs = new Dictionary<string, Group>(StringComparer.OrdinalIgnoreCase);
        foreach (Cand c in rows)
        {
            Group g; int d0; bool sg;
            bool parsed = CodeDist(c.Code, 0, 'a', false, out d0, out sg);
            string key = parsed && sg ? "#row" + c.Row : c.Code;
            if (!gs.TryGetValue(key, out g))
            {
                g = new Group(); g.Code = c.Code; g.Single = parsed && sg;
                int[] st;
                if (g.Single) { g.Total = 1; g.Used = 0; } else if (stat.TryGetValue(c.Code, out st)) { g.Total = st[0]; g.Used = st[1]; }
                gs[key] = g;
            }
            g.Sticks.Add(c); c.Grp = g;
        }
        foreach (Group g in gs.Values) g.Sticks.Sort(Group.CmpStick);
    }

    // 補上清單要顯示的欄位 (GAS Name、VMB Area、VMB SCADA Status)
    static void FillMeta(Cand c, SheetData sd, int r)
    {
        int k;
        if (sd.Find("GAS Name", out k)) c.Gas = sd.Cell(r, k);
        if (sd.Find("VMB Area", out k)) c.Area = sd.Cell(r, k);
        if (sd.Find("VMB Scada Status", out k)) c.Scada = sd.Cell(r, k);
    }
    void SetPool(List<Cand> rows)
    {
        pool = rows;
        suppressSelect = true;
        stickBusy = true;
        FillStickItems("");
        cbStick.SelectedIndex = -1;
        cbStick.Text = "";
        stickBusy = false;
        lbCand.Items.Clear();
        candRanked = new List<Group>(); btnCandUp.Enabled = false; btnCandDown.Enabled = false;
        lblCand.Text = "Book 點位清單 (已篩選 " + rows.Count + " 筆)";
        FillBookList(GroupsOf(rows));
        suppressSelect = false;
        UpdatePipePreview();
    }

    // ===== 步驟 3:先篩選 (VMB Scada Status + Tool Location + Supply Status=空),必須先按 =====
    void FilterStage1()
    {
        SheetData sd = SheetData.Load(null);
        if (sd.LastRow <= sd.HR) { SetStatus(false, "標題列下方沒有資料。"); return; }
        int cScada, cLoc, cSupply;
        bool hasScada = sd.Find("VMB Scada Status", out cScada), hasLoc = sd.Find("Tool Location", out cLoc);
        bool hasSup = sd.Find("Supply Status", out cSupply);
        int cCode = sd.Need("VMB Code"), cStick = sd.FindStick();

        List<KeyValuePair<int, string>> crit = new List<KeyValuePair<int, string>>();
        if (hasScada) AddCrit(crit, cScada, cbScada);
        if (hasLoc) AddCrit(crit, cLoc, cbLoc);
        if (hasSup) crit.Add(new KeyValuePair<int, string>(cSupply, SupplyCrit));
        if (crit.Count == 0) { SetStatus(false, "沒有可篩選的條件:這個工作表沒有 Supply Status 欄位,且 1、2 都選「全部」。"); return; }
        ApplyExcelFilter(sd, crit);

        List<int> matchedRows = new List<int>();
        int forbidden = 0;
        for (int r = sd.HR + 1; r <= sd.LastRow; r++)
        {
            if (sd.Cell(r, cCode).Length == 0 || !Match1(sd, r, crit)) continue;
            if (IsForbiddenStick(sd.Cell(r, cStick))) { forbidden++; continue; }      // VE、V0、V1 禁止使用
            matchedRows.Add(r);
        }

        int cArea, cGas;
        bool hasArea = sd.Find("VMB Area", out cArea), hasGas = sd.Find("GAS Name", out cGas);
        List<Cand> rows = new List<Cand>();
        List<string[]> newAvail = new List<string[]>();
        int cTl; if (!sd.Find("Source /Tool Code", out cTl)) cTl = 0;
        foreach (int r in matchedRows)
        {
            Cand c = new Cand(); c.Row = r; c.Code = sd.Cell(r, cCode); c.Stick = sd.Cell(r, cStick); c.Tool = (cTl > 0 ? sd.Cell(r, cTl) : "").Trim(); FillMeta(c, sd, r);
            int d0; bool s0;
            c.NoPos = !CodeDist(c.Code, 0, 'a', false, out d0, out s0);
            rows.Add(c);
            newAvail.Add(new string[] {
                hasScada ? sd.Cell(r, cScada) : "", hasLoc ? sd.Cell(r, cLoc) : "",
                hasArea ? sd.Cell(r, cArea) : "", hasGas ? sd.Cell(r, cGas) : "" });
        }
        avail = newAvail;
        lastStickCol = cStick > 0 ? cStick : cCode;
        GroupRows(sd, rows, cCode, hasSup, cSupply);
        SetPool(rows);

        if (rows.Count == 0) { ResetStage1(); SetStatus(false, "已套用篩選,但沒有符合條件的資料。"); return; }
        stage1Done = true;
        RebuildAreaGas();   // 依目前 1、2 的選擇,列出可選的 Area 與 GAS Name
        SetStatus(true, "已先篩選" + (hasSup ? " (含 Supply Status =「空」)" : "") + ",共 " + rows.Count + " 筆"
            + (forbidden > 0 ? ",已排除禁用的 Stick (VE、V0、V1) " + forbidden + " 筆" : "") + "。請選 4. VMB Area、5. GAS Name,再填 6. 柱位。");
    }

    // ===== 步驟 6:套用全部條件,依閥箱 (VMB Code) 找最近的 10 組 =====
    void FindNearest()
    {
        if (!stage1Done) { FilterStage1(); if (!stage1Done) return; }       // 自動先篩選一次
        string posText = tbPos.Text.Trim();
        bool hasPos = posText.Length > 0;
        int pn = 0; char pl = 'a';
        if (hasPos && !ParsePos(posText, out pn, out pl))
        { SetStatus(false, "柱位格式不正確,請輸入例如 6/t、6.5/f 或 65f0"); return; }

        SheetData sd = SheetData.Load(null);
        if (sd.LastRow <= sd.HR) { SetStatus(false, "標題列下方沒有資料。"); return; }
        int cScada, cLoc, cArea, cGas, cSupply;
        bool hasScada = sd.Find("VMB Scada Status", out cScada), hasLoc = sd.Find("Tool Location", out cLoc);
        bool hasArea = sd.Find("VMB Area", out cArea), hasGas = sd.Find("GAS Name", out cGas), hasSup = sd.Find("Supply Status", out cSupply);
        int cCode = sd.Need("VMB Code"), cStick = sd.FindStick();

        List<KeyValuePair<int, string>> crit = new List<KeyValuePair<int, string>>();
        if (hasScada) AddCrit(crit, cScada, cbScada);
        if (hasLoc) AddCrit(crit, cLoc, cbLoc);
        if (hasArea)
        {
            List<string> av = mcArea.Selected;
            if (av.Count > 0) crit.Add(new KeyValuePair<int, string>(cArea, string.Join("\u0001", av.ToArray())));
        }
        if (hasGas)
        {
            if (fcGas.Invalid)
            {
                string typed = fcGas.FirstInvalid();
                SetStatus(false, "GAS Name「" + typed + "」不在清單中。" + DiagnoseGas(typed));
                return;
            }
            string gv = fcGas.Value;
            if (gv != null) crit.Add(new KeyValuePair<int, string>(cGas, gv));
        }
        if (hasSup) crit.Add(new KeyValuePair<int, string>(cSupply, SupplyCrit));
        if (crit.Count > 0) ApplyExcelFilter(sd, crit);

        // 每個 VMB Code 在整張表的總點數與已使用點數 (Supply Status 不是空白也不是「空」)
        Dictionary<string, int[]> stat = new Dictionary<string, int[]>(StringComparer.OrdinalIgnoreCase);
        for (int r = sd.HR + 1; r <= sd.LastRow; r++)
        {
            string code = sd.Cell(r, cCode);
            if (code.Length == 0) continue;
            int[] st;
            if (!stat.TryGetValue(code, out st)) { st = new int[2]; stat[code] = st; }
            st[0]++;
            if (hasSup)
            {
                string sup = sd.Cell(r, cSupply);
                if (sup.Length > 0 && sup != "空") st[1]++;
            }
        }

        List<int> matchedRows = new List<int>();
        int forbidden = 0;
        for (int r = sd.HR + 1; r <= sd.LastRow; r++)
        {
            if (sd.Cell(r, cCode).Length == 0 || !Match1(sd, r, crit)) continue;
            if (IsForbiddenStick(sd.Cell(r, cStick))) { forbidden++; continue; }      // VE、V0、V1 禁止使用
            matchedRows.Add(r);
        }

        Dictionary<string, Group> groups = new Dictionary<string, Group>(StringComparer.OrdinalIgnoreCase);
        List<Group> glist = new List<Group>();
        List<Cand> rows = new List<Cand>();
        int cTl; if (!sd.Find("Source /Tool Code", out cTl)) cTl = 0;
        foreach (int r in matchedRows)
        {
            Cand c = new Cand(); c.Row = r; c.Code = sd.Cell(r, cCode); c.Stick = sd.Cell(r, cStick); c.Tool = (cTl > 0 ? sd.Cell(r, cTl) : "").Trim(); FillMeta(c, sd, r);
            int dd; bool single;
            bool parsed = CodeDist(c.Code, pn, pl, hasPos, out dd, out single);
            c.Single = parsed && single;
            c.NoPos = !parsed;
            if (hasPos && parsed) c.Dist = dd;
            rows.Add(c);

            Group g;
            string key = c.Single ? "#row" + r : c.Code;     // 單獨氣源點:一個點就是一組
            if (!groups.TryGetValue(key, out g))
            {
                g = new Group(); g.Code = c.Code; g.Dist = c.Dist; g.Single = c.Single;
                int[] st;
                if (c.Single) { g.Total = 1; g.Used = 0; }
                else if (stat.TryGetValue(c.Code, out st)) { g.Total = st[0]; g.Used = st[1]; }
                groups[key] = g; glist.Add(g);
            }
            g.Sticks.Add(c); c.Grp = g;
        }
        foreach (Group g in glist) g.Sticks.Sort(Group.CmpStick);
        lastStickCol = cStick > 0 ? cStick : cCode;
        int matched = rows.Count;
        int noPos = 0; string firstNoPos = "";
        foreach (Cand r0 in rows) if (r0.NoPos) { noPos++; if (firstNoPos.Length == 0) firstNoPos = r0.Code; }
        string noPosNote = noPos > 0 ? "。另有 " + noPos + " 筆氣源點 (例如 " + firstNoPos + ") 無法得知是幾柱,不計算差值,未列入最近清單" : "";
        if (forbidden > 0) noPosNote += "。已排除禁用的 Stick (VE、V0、V1) " + forbidden + " 筆";

        if (matched == 0) { SetPool(rows); SetStatus(false, "已套用篩選,但沒有符合條件的資料。"); return; }
        if (!hasPos) { SetPool(rows); SetStatus(false, "柱位沒有填!已篩選 " + matched + " 筆 (" + glist.Count + " 組閥箱),但無法計算最近點。請在「6. 柱位」填入 (例如 6/t、6.5/f、65f0) 再按「篩選並找最近點」。"); return; }

        // 依「差值小優先、其次剩餘少的優先」排序,取前 10 組
        List<Group> ranked = new List<Group>();
        foreach (Group g in glist) if (g.Dist >= 0) ranked.Add(g);
        ranked.Sort(Group.CmpPriority);
        List<Group> shown = ranked.GetRange(0, Math.Min(10, ranked.Count));
        int topCount = shown.Count;

        // 填寫分頁的 VMBStick 選單順序:顯示的 10 組 -> 其餘依距離 -> 無法解析距離的
        List<Cand> ordered = new List<Cand>();
        foreach (Group g in shown) ordered.AddRange(g.Sticks);
        for (int i = topCount; i < ranked.Count; i++) ordered.AddRange(ranked[i].Sticks);
        foreach (Group g in glist) if (g.Dist < 0) ordered.AddRange(g.Sticks);
        SetPool(ordered);

        if (shown.Count == 0) { SetStatus(false, "已篩選 " + matched + " 筆,但氣源點代碼都無法得知是幾柱 (例如 " + firstNoPos + "),不計算差值,未列入最近清單。可在「自動填寫」頁的 VMBStick 選單自行選擇。"); return; }

        candRanked = ranked; candPage = 0;      // 要在 SetPool 之後設定 (SetPool 會清掉清單)
        ShowCandPage(0);   // 會同步選好第一個 Stick,並讓 Excel 跳到該列
        Group best = shown[0];
        string defStick = best.Sticks[0].Stick.Length > 0 ? best.Sticks[0].Stick : best.Sticks[0].Code;
        if (best.Single)
            SetStatus(true, "已篩選 " + matched + " 筆、" + glist.Count + " 組" + "。首選:" + best.Code + " (差值 " + best.Dist + ",單獨氣源點)。已帶入自動填寫頁 VMBStick 預設:" + defStick + noPosNote);
        else
            SetStatus(true, "已篩選 " + matched + " 筆、" + glist.Count + " 組" + "。首選:" + best.Code + " (差值 " + best.Dist + "),剩 " + best.Sticks.Count + " 個,已用 " + best.Used + "/" + best.Total + "。已帶入自動填寫頁 VMBStick 預設:" + defStick + noPosNote);
    }

    Label lblCand; Button btnCandUp = new Button(), btnCandDown = new Button(), btnCheckAll;
    List<Group> candRanked = new List<Group>();
    int candPage = 0;

    // 最近的閥箱全部顯示在清單裡 (不再翻頁,用捲軸看)
    const int CandPageSize = 100000;
    void ShowCandPage(int page) { ShowCandPage(page, true); }
    void ShowCandPage(int page, bool select)
    {
        int n = candRanked.Count;
        candPage = 0;
        suppressSelect = true;
        lbCand.Items.Clear();
        for (int i = 0; i < n; i++) lbCand.Items.Add(candRanked[i]);
        suppressSelect = false;
        List<Group> shown = new List<Group>();
        foreach (object go in lbCand.Items) { Group gg = go as Group; if (gg != null) shown.Add(gg); }
        FillBookList(shown);
        lblCand.Text = n == 0 ? "Book 點位清單" : "最近閥箱 共 " + n + " 組 (差值小優先)";
        if (select && lbCand.Items.Count > 0) lbCand.SelectedIndex = 0;
    }

    void GoToStick(Cand c) { }      // 不連 Excel,不跳到儲存格

    // Book 裡符合的列 (標題列 ~ 資料列,GAS TYPE ~ Supply Date) 畫成圖片,存在 Book 同資料夾並複製到剪貼簿 (程式自己畫表格,不用 Excel)
    void ExportBookPicture(string kind)
    {
        SheetData sd = SheetData.Load(null);
        string name;
        HashSet<string> tools = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (kind == "supply")
        {
            name = "已供氣_" + DateTime.Today.ToString("yyyyMMdd") + ".png";
            if (supplyFile != null) foreach (SupRow sr in supplyFile.Rows) if (sr.Tool.Trim().Length > 0) tools.Add(sr.Tool.Trim());
            if (tools.Count == 0) { SetStatus(false, "請先拖入已供氣機台 xlsx。"); return; }
        }
        else
        {
            List<string> qt = SplitTerms(tbToolQ.Text ?? "", false);
            string t0 = qt.Count > 0 ? qt[0] : (fb[1].Text ?? "");
            string t = Regex.Replace(t0, @"[\\/:*?""<>|\s]", "");
            if (t.Length == 0) { SetStatus(false, "請先填入機台碼 (檔名用「機台碼_book.png」)。"); return; }
            name = t + "_book.png";
            tools.Add(t0.Trim());
        }
        int c1, c2;
        if (!sd.Find("GAS TYPE", out c1)) c1 = sd.C0;
        if (!sd.Find("Supply Date", out c2)) c2 = sd.LastCol;
        if (c2 < c1) { int tmp = c1; c1 = c2; c2 = tmp; }
        int cTool = sd.Need("Source /Tool Code");
        if (sd.LastRow <= sd.HR) { SetStatus(false, "標題列下方沒有資料。"); return; }
        List<int> rows = new List<int>();
        for (int r = sd.HR + 1; r <= sd.LastRow; r++) if (tools.Contains(sd.Cell(r, cTool).Trim())) rows.Add(r);
        if (rows.Count == 0) { SetStatus(false, "Book 裡找不到這台機台的列 (Source /Tool Code)。"); return; }
        string dir = bookFile != null && bookFile.Path.Length > 0 ? System.IO.Path.GetDirectoryName(bookFile.Path) : "";
        if (dir.Length == 0 || !System.IO.Directory.Exists(dir)) dir = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
        string path = System.IO.Path.Combine(dir, name);
        BookStyle bst = null;
        try
        {
            List<int> want = new List<int>();
            for (int r = sd.TopHR; r <= sd.HR; r++) want.Add(r);
            want.AddRange(rows);
            bst = BookStyle.Read(OfflineBook.Path, OfflineBook.Sheet, want);
        }
        catch (Exception) { bst = null; }
        using (Bitmap bmp = RenderBookRows(sd, c1, c2, rows, bst))
        {
            try { bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png); }
            catch (Exception ex) { SetStatus(false, "存圖失敗:" + ex.Message); return; }
            bool clip = true; try { Clipboard.SetImage(bmp); } catch (Exception) { clip = false; }
            SetStatus(true, "已輸出圖片 (" + rows.Count + " 列):" + path + (clip ? ",並複製到剪貼簿。" : "。(剪貼簿複製失敗)"));
        }
    }

    // 把標題列與指定的列畫成表格圖 (儲存格填色、字色、粗體、欄寬、列高都照 Book 的樣式)
    static Font MakeFont(string name, float size, FontStyle fs)
    {
        try { return new Font(name, size, fs, GraphicsUnit.Point); }
        catch (Exception) { return new Font("Microsoft JhengHei UI", size, fs, GraphicsUnit.Point); }
    }

    static Bitmap RenderBookRows(SheetData sd, int c1, int c2, List<int> rows, BookStyle bs)
    {
        if (bs == null) bs = new BookStyle();
        List<int> cols = new List<int>();
        for (int c = c1; c <= c2; c++) if (!bs.HiddenCols.Contains(c)) cols.Add(c);
        List<int> all = new List<int>();
        for (int r = sd.TopHR; r <= sd.HR; r++) if (!bs.HiddenRows.Contains(r)) all.Add(r);
        int nh = all.Count;
        foreach (int r in rows) if (!bs.HiddenRows.Contains(r)) all.Add(r);
        int[] w = new int[cols.Count];
        for (int j = 0; j < cols.Count; j++) { int cw; w[j] = bs.ColW.TryGetValue(cols[j], out cw) ? Math.Max(4, cw) : bs.DefColW; }
        int[] h = new int[all.Count];
        for (int i = 0; i < all.Count; i++) { int rh; h[i] = bs.RowH.TryGetValue(all[i], out rh) ? Math.Max(4, rh) : bs.DefRowH; }
        int W = 1, H = 1; foreach (int x in w) W += x; foreach (int y in h) H += y;
        Bitmap bmp = new Bitmap(W, H);
        using (Graphics g = Graphics.FromImage(bmp))
        {
            g.Clear(Color.White);
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
            using (Pen grid = new Pen(Color.FromArgb(0xBF, 0xBF, 0xBF)))
            using (Font f0 = new Font("Microsoft JhengHei UI", 9f))
            {
                int y = 0;
                for (int i = 0; i < all.Count; i++)
                {
                    int x = 0;
                    for (int j = 0; j < cols.Count; j++)
                    {
                        Rectangle rc = new Rectangle(x, y, w[j], h[i]);
                        CellFmt cf; bs.Cells.TryGetValue((long)all[i] * 100000 + cols[j], out cf);
                        if (cf == null) cf = new CellFmt();
                        if (cf.Fill.HasValue) using (SolidBrush b = new SolidBrush(cf.Fill.Value)) g.FillRectangle(b, rc);
                        g.DrawRectangle(grid, rc);
                        object v = sd.V[all[i] - sd.R0, cols[j] - sd.C0];
                        string t;
                        if (v is double && cf.IsDate && (double)v > 20000 && (double)v < 80000) t = new DateTime(1899, 12, 30).AddDays((double)v).ToString("yyyy/MM/dd");
                        else t = SheetData.Txt(v);
                        if (!cf.Wrap) t = t.Replace("\r", " ").Replace("\n", " ");
                        if (t.Length > 0)
                        {
                            FontStyle fs = (cf.Bold ? FontStyle.Bold : FontStyle.Regular) | (cf.Italic ? FontStyle.Italic : FontStyle.Regular);
                            using (Font f = MakeFont(cf.Name, cf.Size, fs))
                            using (SolidBrush tb = new SolidBrush(cf.Fore))
                            using (StringFormat sf = new StringFormat())
                            {
                                sf.Alignment = cf.Align == 1 ? StringAlignment.Center : (cf.Align == 2 || (cf.Align == 0 && v is double)) ? StringAlignment.Far : StringAlignment.Near;
                                sf.LineAlignment = StringAlignment.Center;
                                if (!cf.Wrap) { sf.FormatFlags = StringFormatFlags.NoWrap | StringFormatFlags.NoClip; sf.Trimming = StringTrimming.None; }
                                g.DrawString(t, f, tb, new RectangleF(x + 2, y, w[j] - 4, h[i]), sf);
                            }
                        }
                        x += w[j];
                    }
                    y += h[i];
                }
            }
        }
        return bmp;
    }

    static string XlCol(int n) { string s = ""; while (n > 0) { int m = (n - 1) % 26; s = (char)('A' + m) + s; n = (n - 1) / 26; } return s; }

    static bool ImageIsBlank(string path)
    {
        try
        {
            using (Image im0 = Image.FromFile(path)) using (Bitmap bm = new Bitmap(im0))
            {
                int stepX = Math.Max(1, bm.Width / 120), stepY = Math.Max(1, bm.Height / 120);
                for (int y = 0; y < bm.Height; y += stepY) for (int x = 0; x < bm.Width; x += stepX)
                { Color c = bm.GetPixel(x, y); if (c.A > 0 && (c.R < 245 || c.G < 245 || c.B < 245)) return false; }
            }
            return true;
        }
        catch (Exception) { return false; }
    }

    static bool CopyImageFile(string path)
    {
        try { using (Image im = Image.FromFile(path)) { Clipboard.SetImage(new Bitmap(im)); } return true; }
        catch (Exception) { return false; }
    }

    // 使用率檔「變更說明」裡這台機台的列 (Date ~ Description) 輸出成圖片,存在使用率檔同資料夾並複製到剪貼簿
    bool usagePicDone;
    void ExportUsagePicture()
    {
        if (usageFile == null) { SetStatus(false, "請先拖入使用率 xlsx。"); return; }
        string tool = UsageToolCode();
        if (tool.Length == 0) { SetStatus(false, "請在「機台碼」欄輸入機台碼 (或先匯入表單/單線圖)。"); return; }
        UsageFile u;
        try { u = UsageFile.Load(usageFile.Path); }
        catch (Exception ex) { SetStatus(false, "讀取使用率檔失敗:" + ex.Message); return; }
        string err; Bitmap bmp = u.RenderLog(tool, out err);
        if (bmp == null) { SetStatus(false, err); return; }
        string path = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(u.Path), Regex.Replace(tool, @"[\\/:*?""<>|\s]", "") + "_使用率.png");
        using (bmp)
        {
            bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
            bool clip = true; try { Clipboard.SetImage(bmp); } catch (Exception) { clip = false; }
            SetStatus(true, "已輸出使用率圖片:" + path + (clip ? ",並複製到剪貼簿。" : "。(剪貼簿複製失敗)"));
        }
        usagePicDone = true; tabs.SelectedIndex = 1; RefreshSteps();      // 步驟 4 完成,跳到步驟 5
    }

    void ClearFilter()
    {
        try { ReloadLists(); } catch (Exception) { }
        ResetStage1();
        SetPool(new List<Cand>());
        SetStatus(true, "已清除篩選條件。");
    }

    const string EmptySupply = "空";

    // 檢查 Area:VMB Scada Status 要跟 VMB Area 的區域一致 (例:Area「A1 L20 P2」→ Scada Status 應為 A1)
    void CheckArea()
    {
        SheetData sd = SheetData.Load(null);
        if (sd.LastRow <= sd.HR) { SetStatus(false, "標題列下方沒有資料。"); return; }
        int cScada, cArea;
        if (!sd.Find("VMB Scada Status", out cScada) || !sd.Find("VMB Area", out cArea))
        { SetStatus(false, "這個工作表沒有「VMB Scada Status」或「VMB Area」欄位。"); return; }

        List<int> rows = new List<int>();
        List<string> fixes = new List<string>();
        Dictionary<string, int> pairs = new Dictionary<string, int>();
        for (int r = sd.HR + 1; r <= sd.LastRow; r++)
        {
            string area = sd.Cell(r, cArea).Trim();
            Match m = Regex.Match(area, @"^([A-Za-z]\d+(?:-\d+)?)");
            if (!m.Success) continue;
            string want = m.Groups[1].Value.ToUpper();
            string cur = sd.Cell(r, cScada).Trim();
            if (cur.Length == 0 || string.Equals(cur, want, StringComparison.OrdinalIgnoreCase)) continue;
            rows.Add(r); fixes.Add(want);
            string key = cur + " → " + want + "  (VMB Area 例:" + area + ")";
            int n; pairs.TryGetValue(key, out n); pairs[key] = n + 1;
        }
        if (rows.Count == 0) { SetStatus(true, "VMB Scada Status 與 VMB Area 都一致,沒有要修改的列。"); return; }

        StringBuilder msg = new StringBuilder();
        msg.AppendLine("找到 " + rows.Count + " 列的 VMB Scada Status 與 VMB Area 的區域不一致。");
        msg.AppendLine("要把 VMB Scada Status 改成 VMB Area 的區域嗎?");
        msg.AppendLine();
        int shown = 0;
        foreach (KeyValuePair<string, int> kv in pairs)
        {
            if (shown++ >= 10) { msg.AppendLine("…"); break; }
            msg.AppendLine(kv.Value + " 列:" + kv.Key);
        }
        msg.AppendLine();
        msg.AppendLine("此操作無法用 Ctrl+Z 復原,建議先備份。");
        if (MessageBox.Show(this, msg.ToString(), "確認檢查 Area", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
        { SetStatus(false, "已取消。"); return; }

        for (int i = 0; i < rows.Count; i++) WriteText(rows[i], cScada, fixes[i]);
        if (CommitBook().Length > 0) return;
        try { ReloadLists(); } catch (Exception) { }
        ResetStage1();
        SetStatus(true, "已修正 " + rows.Count + " 列的 VMB Scada Status。請重新按 3 篩選。");
    }

    // 檢查已移除機台:整張表中 Source /Tool Code 是空的、但 Supply Status 還是「預排」的列,
    // 代表機台已被移除,把自動填寫的欄位清空,Supply Status 改回「空」
    void CheckRemoved()
    {
        SheetData sd = SheetData.Load(null);
        if (sd.LastRow <= sd.HR) { SetStatus(false, "標題列下方沒有資料。"); return; }
        int cTool = sd.Need("Source /Tool Code");
        int cSup = sd.Need("Supply Status");
        int cCode = sd.Need("VMB Code"), cStick = sd.FindStick();

        List<int> rows = new List<int>();
        for (int r = sd.HR + 1; r <= sd.LastRow; r++)
        {
            if (sd.Cell(r, cCode).Length == 0) continue;
            if (sd.Cell(r, cTool).Length > 0) continue;
            if (!Eq(Sq(sd.Cell(r, cSup)), Sq(DefaultSupply))) continue;
            rows.Add(r);
        }
        if (rows.Count == 0)
        {
            SetStatus(true, "沒有已移除機台:找不到「Source /Tool Code」是空的、Supply Status 為「" + DefaultSupply + "」的列。");
            return;
        }

        List<int> clearCols = new List<int>();
        List<string> names = new List<string>();
        foreach (string h in FillHeaders)
        {
            int cc;
            if (sd.Find(h, out cc) && !clearCols.Contains(cc)) { clearCols.Add(cc); names.Add(h); }
        }
        bool pipeAdded = false;
        foreach (int pc in sd.PipeCols)
            if (!clearCols.Contains(pc)) { clearCols.Add(pc); pipeAdded = true; }
        if (pipeAdded) names.Add("管線長度");

        StringBuilder msg = new StringBuilder();
        msg.AppendLine("找到 " + rows.Count + " 列的 Source /Tool Code 是空的,但 Supply Status 還是「" + DefaultSupply + "」(機台已移除)。");
        msg.AppendLine("要清除這些列「自動填寫」的欄位,並把 Supply Status 改回「" + EmptySupply + "」嗎?");
        msg.AppendLine();
        for (int i = 0; i < Math.Min(8, rows.Count); i++)
        {
            int r = rows[i];
            string code = sd.Cell(r, cCode), stick = sd.Cell(r, cStick);
            msg.AppendLine("第 " + r + " 列:" + (stick.Length > 0 ? code + "-" + stick : code));
        }
        if (rows.Count > 8) msg.AppendLine("… 共 " + rows.Count + " 列");
        msg.AppendLine();
        msg.AppendLine("清除的欄位:" + string.Join("、", names.ToArray()));
        msg.AppendLine("此操作無法用 Ctrl+Z 復原,建議先備份。");
        if (MessageBox.Show(this, msg.ToString(), "確認清除已移除機台", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
        { SetStatus(false, "已取消。"); return; }

        foreach (int r in rows)
        {
            foreach (int c in clearCols) BookDoc.Clear(r, c);
            BookDoc.Set(r, cSup, EmptySupply);
        }
        if (CommitBook().Length > 0) return;
        SetPool(new List<Cand>());
        ResetStage1();
        SetStatus(true, "已清除 " + rows.Count + " 列已移除機台的填寫內容,Supply Status 改回「" + EmptySupply + "」。請重新按 3 篩選。");
    }

    // 清除填寫:把目前選到的點位那一列的「自動填寫」欄位清空,Supply Status 改回「空」
    void ClearFill()
    {
        SheetData sd = SheetData.Load(null);
        // 清除目前選到的點位那一列 (清單選的 VMBStick)
        List<int> rows = new List<int>();
        bool wasTool = toolMode;
        if (toolMode)
        {
            foreach (ListViewItem it in lvBook.CheckedItems) { ToolRow tr = it.Tag as ToolRow; if (tr != null) rows.Add(tr.Row); }
            if (rows.Count == 0) { SetStatus(false, "請先在清單勾選要清除的列 (可按右上角「全選」)。"); return; }
            foreach (int rr in rows) if (rr <= sd.HR || rr > sd.LastRow) { SetStatus(false, "資料列已變動,請重新按「篩選機台碼」。"); return; }
        }
        else
        {
            Cand cur = CurrentStick();
            if (cur == null) { SetStatus(false, "請先在上方選擇要清除的 VMBStick (或在清單點選那一列)。"); return; }
            if (cur.Row <= sd.HR || cur.Row > sd.LastRow) { SetStatus(false, "資料列已變動,請重新篩選。"); return; }
            rows.Add(cur.Row);
        }

        // 要清除的欄位 = 「自動填寫」會填的欄位 + 管線長度欄
        List<int> clearCols = new List<int>();
        List<string> names = new List<string>();
        foreach (string h in FillHeaders)
        {
            int cc;
            if (sd.Find(h, out cc) && !clearCols.Contains(cc)) { clearCols.Add(cc); names.Add(h); }
        }
        bool pipeAdded = false;
        foreach (int pc in sd.PipeCols)
            if (!clearCols.Contains(pc)) { clearCols.Add(pc); pipeAdded = true; }
        if (pipeAdded) names.Add("管線長度");
        int cSup = sd.Need("Supply Status");
        int cCode = sd.Need("VMB Code"), cStick = sd.FindStick();
        int cTool; if (!sd.Find("Source /Tool Code", out cTool)) cTool = 0;

        StringBuilder msg = new StringBuilder();
        msg.AppendLine("要清除以下 " + rows.Count + " 列「自動填寫」的欄位,並把 Supply Status 改回「" + EmptySupply + "」嗎?");
        msg.AppendLine();
        for (int i = 0; i < Math.Min(6, rows.Count); i++)
        {
            int r = rows[i];
            string code = sd.Cell(r, cCode), stick = sd.Cell(r, cStick), tool = sd.Cell(r, cTool);
            msg.AppendLine("第 " + r + " 列:" + (stick.Length > 0 ? code + "-" + stick : code) + (tool.Length > 0 ? "   機台:" + tool : "") + "   狀態:" + sd.Cell(r, cSup));
        }
        if (rows.Count > 6) msg.AppendLine("… 共 " + rows.Count + " 列");
        msg.AppendLine();
        msg.AppendLine("清除的欄位:" + string.Join("、", names.ToArray()));
        int notPre = 0;
        foreach (int r in rows) if (sd.Cell(r, cSup) != DefaultSupply) notPre++;
        if (notPre > 0) msg.AppendLine("注意:有 " + notPre + " 列的 Supply Status 不是「" + DefaultSupply + "」。");
        msg.AppendLine("此操作無法用 Ctrl+Z 復原。");
        if (MessageBox.Show(this, msg.ToString(), "確認清除", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
        { SetStatus(false, "已取消。"); return; }

        foreach (int r in rows)
        {
            foreach (int c in clearCols) BookDoc.Clear(r, c);
            BookDoc.Set(r, cSup, EmptySupply);
        }
        if (CommitBook().Length > 0) return;

        // 狀態已改變:清掉舊的篩選結果,要求重新篩選
        SetPool(new List<Cand>());
        ResetStage1();
        if (wasTool) { ShowToolRows(); SetStatus(true, "已清除 " + rows.Count + " 列:自動填寫的欄位已清空,Supply Status 改回「" + EmptySupply + "」。"); return; }
        SetStatus(true, "已清除 " + rows.Count + " 列:自動填寫的欄位已清空,Supply Status 改回「" + EmptySupply + "」。請重新按 3 篩選。");
    }

    // ===== 自動填寫固定欄位 =====
    // 6 位數 (YYMMDD) 轉成 yyyy/MM/dd,例如 261011 -> 2026/10/11;不是 6 位數就原樣回傳;日期不合法回傳 null
    static string NormalizeDate(string t)
    {
        if (!Regex.IsMatch(t, @"^\d{6}$")) return t;
        int yy = int.Parse(t.Substring(0, 2)), mm = int.Parse(t.Substring(2, 2)), dd = int.Parse(t.Substring(4, 2));
        try { return new DateTime(2000 + yy, mm, dd).ToString("yyyy/MM/dd", CultureInfo.InvariantCulture); }
        catch (Exception) { return null; }
    }

    static void WriteText(int row, int col, string v) { BookDoc.Set(row, col, v); }
    // 把暫存的修改一次寫進 Book 檔;失敗回傳錯誤訊息 (空字串 = 成功)
    string CommitBook()
    {
        string err = BookDoc.Commit(OfflineBook.Path, OfflineBook.Sheet);
        if (err.Length > 0) { BookDoc.Discard(); SetStatus(false, err); }
        return err;
    }

    void ApplyFill()
    {
        Cand c = CurrentStick();
        if (c == null && cbStick.Text.Trim().Length > 0 && TryResolveTyped()) c = CurrentStick();
        if (c == null)
        {
            if (cbStick.Text.Trim().Length == 0)
                SetStatus(false, "請先在上方選擇 VMBStick:從「篩選」分頁的結果選,或直接輸入 VMB Code-VMBStick (例如 VB0111AAA_50s0-S5)。");
            return;
        }
        if (IsForbiddenStick(c.Stick)) { SetStatus(false, "VMBStick「" + c.Stick + "」禁止使用 (VE、V0、V1)。"); return; }

        // 開Tee 數量檢查:0、1 不能開Tee
        int teeN = 0;
        if (chkTee.Checked)
        {
            int n;
            if (!int.TryParse(numTee.Text.Trim(), out n)) n = -1;
            if (n < 2)
            {
                MessageBox.Show(this, "開Tee數量不可為 0 或 1,請輸入 2 以上的數字。", "警示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                SetStatus(false, "開Tee數量不可為 0 或 1。");
                return;
            }
            teeN = n;
        }
        bool tee = teeN > 0;

        // 開Tee:每個 Tee 各自的 Tool Chamber 都要填
        string[] chambers = null;
        if (tee)
        {
            chambers = new string[teeN];
            for (int k = 0; k < teeN; k++)
            {
                string t = (k < teeBoxes.Count) ? teeBoxes[k].Text.Trim() : "";
                if (t.Length == 0)
                {
                    MessageBox.Show(this, "請填寫每一個 Tee 的 Tool Chamber (共 " + teeN + " 格)。", "警示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    SetStatus(false, "請填寫每一個 Tee 的 Tool Chamber (共 " + teeN + " 格)。");
                    return;
                }
                chambers[k] = t;
            }
        }

        // 有格子沒填:跳視窗確認是否仍要填入
        List<string> blanks = new List<string>();
        for (int i = 0; i < FillHeaders.Length; i++)
        {
            if (i == 8 || (tee && i == 2)) continue;
            if (fb[i].Text.Trim().Length == 0) blanks.Add(FillHeaders[i]);
        }
        if (blanks.Count > 0)
        {
            if (MessageBox.Show(this, "以下欄位沒有填寫:\n\n  " + string.Join("\n  ", blanks.ToArray()) + "\n\n確定要這樣填入嗎?",
                "確認填入", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            { SetStatus(false, "已取消填入 (有 " + blanks.Count + " 格沒填)。"); return; }
        }

        StringBuilder warn = new StringBuilder();
        List<string[]> items = new List<string[]>();   // {欄位標題, 值}
        bool any = false;
        for (int i = 0; i < FillHeaders.Length; i++)
        {
            if (tee && i == 2) continue;      // 開Tee:Tool Chamber 由下方各 Tee 的填寫格決定
            string v = (i == 8) ? FixedVendor : fb[i].Text.Trim();
            if (v.Length == 0) continue;
            if (i == 7 || i == 9)
            {
                string nd = NormalizeDate(v);
                if (nd == null) { SetStatus(false, FillHeaders[i] + " 的日期不正確 (格式:261011 或 2026/10/11)。"); return; }
                v = nd;
            }
            items.Add(new string[] { FillHeaders[i], v });
            if (i != 8) any = true;
        }
        string sv = cbSupply.Text.Trim();
        if (sv.Length > 0 && sv != NoChange) { items.Add(new string[] { "Supply Status", sv }); any = true; }
        string pipeVal = null;
        if (chkPipe.Checked)
        {
            if (c.Dist >= 0)
            {
                pipeVal = PipeLen(c.Dist).ToString(CultureInfo.InvariantCulture);
                any = true;
            }
            else if (c.NoPos)
                MessageBox.Show(this, "氣源點「" + c.Code + "」這種格式無法得知是幾柱、數字是多少,所以不計算長度差值,管線長度欄位不會填入,請自行填寫。",
                    "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
            else warn.AppendLine("此列沒有差值 (未輸入柱位),管線長度欄位將不會填入。");
        }
        if (tee) any = true;
        if (!any) { SetStatus(false, "請至少輸入一個欄位的內容。"); return; }

        SheetData sd = SheetData.Load(null);
        int row = c.Row;
        if (row <= sd.HR || row > sd.LastRow || sd.Cell(row, sd.FindStick()) != c.Stick || sd.Cell(row, sd.Need("VMB Code")) != c.Code)
        { SetStatus(false, "資料列已變動,請重新篩選後再填寫。"); return; }

        string sup = sd.Cell(row, sd.Need("Supply Status"));
        if (!IsEmptySupply(sup)) warn.AppendLine("這一列的 Supply Status 是「" + sup + "」,不是「空」。");
        // 管線長度:填入所有標題含 Pipe Length 的欄位
        if (pipeVal != null)
        {
            if (sd.PipeCols.Count == 0) throw new Exception("找不到管線長度欄 (標題需是「GC→VMB GC→VDB VDB→VMB VMB→VMB Stick→Tool Stick→R.B Stick→V.P Pipe Length(M)」或「VDB→VMB Stick→Tool Stick→R.B Stick→V.P Pipe Length (M)」)。");
            for (int k = 0; k < sd.PipeCols.Count; k++)
                items.Add(new string[] { SheetData.PipeHeader + "#" + k, pipeVal });
        }
        int[] cols = new int[items.Count];
        for (int i = 0; i < items.Count; i++)
        {
            cols[i] = sd.ColOf(items[i][0]);
            if (items[i][0] == "Supply Status") continue;
            string old = sd.Cell(row, cols[i]);
            if (old.Length > 0 && old != items[i][1])
                warn.AppendLine(SheetData.ShowName(items[i][0]) + " 目前已有內容:" + old + " → 將改為 " + items[i][1]);
        }
        if (tee)
        {
            string oldCh = sd.Cell(row, sd.Need("Tool Chamber"));
            if (oldCh.Length > 0 && oldCh != TeeSourceChamber)
                warn.AppendLine("第 " + row + " 列的 Tool Chamber 目前是「" + oldCh + "」,將改為「" + TeeSourceChamber + "」。");
            warn.AppendLine("開Tee:在第 " + row + " 列下方插入 " + teeN + " 列,複製第 " + row + " 列的資料 (不含自動填寫的欄位),"
                + "自動填寫的內容與各自的 Tool Chamber 填入這 " + teeN + " 列,VMBStick 若為空白才依序填 1~" + teeN + " (已有數值則沿用)"
                + ";第 " + row + " 列也會填入自動填寫的內容,Tool Chamber 固定填「" + TeeSourceChamber + "」。此操作無法用 Ctrl+Z 復原。");
        }
        if (warn.Length > 0)
        {
            string who = c.Stick.Length > 0 ? "VMBStick「" + c.Stick + "」" : "氣源點「" + c.Code + "」";
            DialogResult dr = MessageBox.Show(this, warn.ToString() + "\n仍要" + (tee ? "開Tee" : "寫入") + " " + who + " (第 " + row + " 列) 嗎?", "確認",
                MessageBoxButtons.YesNo, tee ? MessageBoxIcon.Question : MessageBoxIcon.Warning);
            if (dr != DialogResult.Yes) { SetStatus(false, "已取消。"); return; }
        }

        string target = c.Stick.Length > 0 ? "VMBStick「" + c.Stick + "」" : "氣源點「" + c.Code + "」";
        if (tee)
        {
            MessageBox.Show(this, "開Tee 需要在 Book 中間插入列。\nBook 有公式、合併儲存格與備註,直接改檔很容易弄壞,所以這個程式不處理。\n\n請在 Excel 手動插入 " + teeN + " 列並複製資料,\n其他欄位仍可用「寫入」填入。",
                "開Tee 不支援", MessageBoxButtons.OK, MessageBoxIcon.Information);
            SetStatus(false, "開Tee 需要插入列,程式不處理 (請在 Excel 手動插入)。");
            return;
        }

        string fam = BookFamily(System.IO.Path.GetFileName(OfflineBook.Path));
        for (int i = 0; i < items.Count; i++)
        {
            WriteText(row, cols[i], items[i][1]);
            if (items[i][0] == "Source /Tool Code" && items[i][1].Length > 0 && (fam == "A3" || fam == "A3-2")) BookDoc.SetRed(row, cols[i]);     // A3 / A3-2 Book:機台碼預設紅字
        }
        if (CommitBook().Length > 0) return;
        SetStatus(true, "已寫入 " + target + " (第 " + row + " 列),共 " + items.Count + " 個欄位。");
        string before = fb[2].Text;
        AdvanceChamber();
        if (fb[2].Text != before) SetStatus(true, "已寫入 " + target + " (第 " + row + " 列),共 " + items.Count + " 個欄位。Tool Chamber 已換成下一個 TPOC:" + fb[2].Text + "。");
    }

    // ---- 自動更新 (開啟時背景檢查 GitHub 上的 version.txt;有新版先詢問,同意才下載並重開) ----
    const string UpdBase = "https://raw.githubusercontent.com/amd10614-hub/book-quick-tool/main/";
    bool updBusy;
    ToolTip updTip;
    Timer updTimer;
    string updDeclined = "";

    void StartUpdateCheck(bool manual)
    {
        if (updBusy) return;
        updBusy = true;
        System.Threading.ThreadPool.QueueUserWorkItem(delegate
        {
            string ver = null, file = null, err = null;
            try
            {
                System.Net.ServicePointManager.SecurityProtocol = (System.Net.SecurityProtocolType)3072 | System.Net.SecurityProtocolType.Tls;
                using (System.Net.WebClient wc = new System.Net.WebClient())
                {
                    wc.Encoding = Encoding.UTF8;
                    wc.CachePolicy = new System.Net.Cache.RequestCachePolicy(System.Net.Cache.RequestCacheLevel.BypassCache);
                    wc.Headers[System.Net.HttpRequestHeader.CacheControl] = "no-cache";
                    string t = wc.DownloadString(UpdBase + "versionA.txt?t=" + DateTime.UtcNow.Ticks);
                    string[] ln = t.Replace("\r", "").Split(new char[] { '\n' });
                    ver = ln[0].Trim();
                    file = ln.Length > 1 ? ln[1].Trim() : "";
                }
            }
            catch (Exception ex) { err = ex.Message; }
            try { BeginInvoke(new MethodInvoker(delegate { OnUpdateInfo(manual, ver, file, err); })); }
            catch (Exception) { updBusy = false; }
        });
    }

    void OnUpdateInfo(bool manual, string ver, string file, string err)
    {
        updBusy = false;
        string when = DateTime.Now.ToString("HH:mm:ss");
        if (err != null || string.IsNullOrEmpty(ver) || string.IsNullOrEmpty(file))
        {
            updTip.SetToolTip(lblVer, "上次檢查 " + when + " 失敗:" + (err ?? "版本檔內容不正確") + "\n點一下重新檢查");
            if (manual) MessageBox.Show(this, "無法檢查更新(請確認電腦可連到網路)。\n" + (err ?? "版本檔內容不正確"), "檢查更新", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        Version cur, nw;
        try { cur = new Version(AppVersion.Replace("A ", "").Trim()); nw = new Version(ver); }
        catch (Exception) { return; }
        if (nw <= cur)
        {
            lblVer.Text = AppVersion; lblVer.ForeColor = Ui.Muted;
            updTip.SetToolTip(lblVer, "上次檢查 " + when + ":已是最新版\n點一下重新檢查");
            if (manual) MessageBox.Show(this, "目前已是最新版 (" + AppVersion + ")。", "檢查更新", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        lblVer.Text = "\u2191 " + ver; lblVer.ForeColor = Ui.Err;                 // 版本號位置顯示有新版
        updTip.SetToolTip(lblVer, "有新版 " + ver + ",點一下更新");
        if (!manual && updDeclined == ver) return;                                  // 選過「否」的版本,不再自動跳視窗
        if (MessageBox.Show(this, "有新版 " + ver + " (目前 " + AppVersion.Replace("A ", "") + ")。\n\n要現在更新嗎?\n會下載新版 exe 放在同一個資料夾,舊版會自動刪除,程式會自動重開。",
            "SG填表器 更新", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) { updDeclined = ver; return; }
        DoUpdate(ver, file);
    }

    void DoUpdate(string ver, string file)
    {
        try
        {
            string self = Application.ExecutablePath;
            string dir = System.IO.Path.GetDirectoryName(self);
            string name = System.IO.Path.GetFileName(file);                       // 只取檔名,避免路徑
            if (!name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase)) throw new Exception("版本檔格式不正確");
            string final = System.IO.Path.Combine(dir, name);                           // 檔名用版本檔指定的 (不帶版本)
            bool swap = string.Equals(final, self, StringComparison.OrdinalIgnoreCase);
            string target = swap ? System.IO.Path.Combine(dir, "SG填表器.new.exe") : final;
            string tmp = target + ".download";
            Cursor = Cursors.WaitCursor;
            byte[] data;
            System.Net.ServicePointManager.SecurityProtocol = (System.Net.SecurityProtocolType)3072 | System.Net.SecurityProtocolType.Tls;
            using (System.Net.WebClient wc = new System.Net.WebClient())
                data = wc.DownloadData(UpdBase + "releases/A/" + Uri.EscapeDataString(file) + "?t=" + DateTime.UtcNow.Ticks);
            Cursor = Cursors.Default;
            if (data.Length < 100000 || data[0] != 0x4D || data[1] != 0x5A) throw new Exception("下載的檔案不完整");
            System.IO.File.WriteAllBytes(tmp, data);
            string fv = System.Diagnostics.FileVersionInfo.GetVersionInfo(tmp).FileVersion ?? "";
            bool verOk = fv.StartsWith(ver + ".", StringComparison.Ordinal) || fv == ver;
            if (!verOk)      // 數字比對 (2.02 的檔案版本會被寫成 2.2.0.0)
            {
                try { Version vf = new Version(fv), vw = new Version(ver); verOk = vf.Major == vw.Major && vf.Minor == vw.Minor; } catch (Exception) { }
            }
            if (!verOk)
            {
                System.IO.File.Delete(tmp);
                throw new Exception("下載的版本 (" + fv + ") 與預期的 " + ver + " 不符");
            }
            if (System.IO.File.Exists(target)) System.IO.File.Delete(target);
            System.IO.File.Move(tmp, target);
            System.Diagnostics.ProcessStartInfo psi = new System.Diagnostics.ProcessStartInfo(target, (swap ? "--swap \"" : "--replace \"") + self + "\"");
            psi.WorkingDirectory = dir;
            System.Diagnostics.Process.Start(psi);
            Application.Exit();
        }
        catch (Exception ex)
        {
            Cursor = Cursors.Default;
            MessageBox.Show(this, "更新失敗,目前版本仍可繼續使用。\n" + ex.Message + "\n\n可到 https://github.com/amd10614-hub/book-quick-tool/tree/main/releases/A 手動下載。",
                "SG填表器 更新", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    [STAThread]
    static void Main(string[] args)
    {
        // 同檔名更新:新版 (SG填表器.new.exe) 等舊版結束後蓋過去,再用原檔名重新啟動,並刪掉自己
        if (args != null && args.Length >= 2 && args[0] == "--swap")
        {
            string old0 = args[1]; bool ok = false;
            for (int i = 0; i < 40 && !ok; i++)
            {
                try { System.IO.File.Copy(Application.ExecutablePath, old0, true); ok = true; }
                catch (Exception) { System.Threading.Thread.Sleep(400); }
            }
            if (ok)
            {
                System.Diagnostics.ProcessStartInfo p2 = new System.Diagnostics.ProcessStartInfo(old0, "--replace \"" + Application.ExecutablePath + "\"");
                p2.WorkingDirectory = System.IO.Path.GetDirectoryName(old0);
                System.Diagnostics.Process.Start(p2);
                return;
            }
        }
        // 更新後由新版啟動:等舊版結束後把它刪掉
        if (args != null && args.Length >= 2 && args[0] == "--replace")
        {
            string old = args[1];
            for (int i = 0; i < 25; i++)
            {
                try { if (System.IO.File.Exists(old)) System.IO.File.Delete(old); break; }
                catch (Exception) { System.Threading.Thread.Sleep(400); }
            }
        }
        try
        {
            using (Graphics g0 = Graphics.FromHwnd(IntPtr.Zero)) Ui.S = Math.Max(1f, g0.DpiX / 96f);
            string qs = Environment.GetEnvironmentVariable("QBSCALE");
            if (qs != null) Ui.S = float.Parse(qs, CultureInfo.InvariantCulture);
        }
        catch (Exception) { }
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.Run(new MainForm());
    }
}
