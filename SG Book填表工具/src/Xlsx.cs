// SG Book填表工具 - xlsx 讀寫 (不需要 Excel)
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace SGFill
{
    public class XRow
    {
        public int R;
        public float Ht;
        public string[] V = new string[0];
        public int[] S = new int[0];
        public bool[] F = new bool[0];
        public string Get(int c) { return (c > 0 && c < V.Length && V[c] != null) ? V[c] : ""; }
        public int Style(int c) { return (c > 0 && c < S.Length) ? S[c] : -1; }
        public void Set(int c, string v)
        {
            if (c <= 0) return;
            if (c >= V.Length)
            {
                Array.Resize(ref V, c + 1); Array.Resize(ref S, c + 1); Array.Resize(ref F, c + 1);
            }
            V[c] = v;
        }
    }

    public class XSheet
    {
        public string Name;
        public Dictionary<int, XRow> Rows = new Dictionary<int, XRow>();
        public int MaxRow, MaxCol;
        public Dictionary<int, double> ColWidth = new Dictionary<int, double>();
        public Dictionary<int, int> ColStyle = new Dictionary<int, int>();
        public HashSet<int> HiddenCols = new HashSet<int>();
        public double DefaultColWidth = 9;
        public double DefaultRowHeight = 15;
        public XRow Row(int r) { XRow x; return Rows.TryGetValue(r, out x) ? x : null; }
        public string Get(int r, int c) { var x = Row(r); return x == null ? "" : x.Get(c); }
    }

    public class XFont
    {
        public string Name = "Calibri";
        public float Size = 11;
        public bool Bold, Italic;
        public Color Color = Color.Black;
    }

    public class XXf
    {
        public int NumFmtId, FontId, FillId;
        public bool Wrap;
        public string HAlign = "", VAlign = "";
    }

    public class XStyles
    {
        public List<XFont> Fonts = new List<XFont>();
        public List<Color?> Fills = new List<Color?>();
        public List<XXf> Xfs = new List<XXf>();
        public Dictionary<int, string> NumFmts = new Dictionary<int, string>();

        public XXf Xf(int i) { return (i >= 0 && i < Xfs.Count) ? Xfs[i] : (Xfs.Count > 0 ? Xfs[0] : new XXf()); }
        public XFont Font(int xf) { var x = Xf(xf); return (x.FontId >= 0 && x.FontId < Fonts.Count) ? Fonts[x.FontId] : new XFont(); }
        public Color? Fill(int xf) { var x = Xf(xf); return (x.FillId >= 0 && x.FillId < Fills.Count) ? Fills[x.FillId] : null; }
        public bool IsDate(int xf)
        {
            if (xf < 0 || xf >= Xfs.Count) return false;
            int id = Xfs[xf].NumFmtId;
            string code; NumFmts.TryGetValue(id, out code);
            return Xlsx.IsDateFormat(id, code);
        }
    }

    public class SheetRef { public string Name; public string Part; }

    public class XlsxLockedException : Exception
    {
        public XlsxLockedException(string path) : base("檔案被其他程式 (Excel) 開著，請先關閉：\n" + path) { }
    }

    public static class Xlsx
    {
        public static readonly XNamespace NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        static readonly XNamespace NSR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        static readonly XNamespace NSPR = "http://schemas.openxmlformats.org/package/2006/relationships";
        static readonly XNamespace NSA = "http://schemas.openxmlformats.org/drawingml/2006/main";

        static readonly string[] Indexed = {
            "000000","FFFFFF","FF0000","00FF00","0000FF","FFFF00","FF00FF","00FFFF",
            "000000","FFFFFF","FF0000","00FF00","0000FF","FFFF00","FF00FF","00FFFF",
            "800000","008000","000080","808000","800080","008080","C0C0C0","808080",
            "9999FF","993366","FFFFCC","CCFFFF","660066","FF8080","0066CC","CCCCFF",
            "000080","FF00FF","FFFF00","00FFFF","800080","800000","008080","0000FF",
            "00CCFF","CCFFFF","CCFFCC","FFFF99","99CCFF","FF99CC","CC99FF","FFCC99",
            "3366FF","33CCCC","99CC00","FFCC00","FF9900","FF6600","666699","969696",
            "003366","339966","003300","333300","993300","993366","333399","333333" };

        public static byte[] ReadAllBytesShared(string path)
        {
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            {
                var ms = new MemoryStream();
                fs.CopyTo(ms);
                return ms.ToArray();
            }
        }

        public static void EnsureWritable(string path)
        {
            try
            {
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { }
            }
            catch (IOException) { throw new XlsxLockedException(path); }
            catch (UnauthorizedAccessException) { throw new XlsxLockedException(path); }
        }

        public static int ColIndex(string letters)
        {
            int n = 0;
            foreach (char ch in letters)
            {
                char c = char.ToUpperInvariant(ch);
                if (c < 'A' || c > 'Z') break;
                n = n * 26 + (c - 'A' + 1);
            }
            return n;
        }

        public static string ColName(int idx)
        {
            var sb = new StringBuilder();
            while (idx > 0) { int m = (idx - 1) % 26; sb.Insert(0, (char)('A' + m)); idx = (idx - 1) / 26; }
            return sb.ToString();
        }

        public static void SplitRef(string r, out int col, out int row)
        {
            int i = 0;
            while (i < r.Length && char.IsLetter(r[i])) i++;
            col = ColIndex(r.Substring(0, i));
            int.TryParse(r.Substring(i), out row);
        }

        public static bool IsDateFormat(int id, string code)
        {
            if ((id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 45 && id <= 47) || (id >= 50 && id <= 58)) return true;
            if (string.IsNullOrEmpty(code)) return false;
            string c = Regex.Replace(code, "\"[^\"]*\"|\\[[^\\]]*\\]|\\\\.", "");
            c = c.ToLowerInvariant();
            if (c == "general") return false;
            return c.IndexOfAny(new[] { 'y', 'd', 'h', 's' }) >= 0 || (c.Contains("m") && !c.Contains("0"));
        }

        // ---------------------------------------------------------------- reading
        public class Reader
        {
            public string Path;
            byte[] data;
            ZipArchive zip;
            public List<SheetRef> Sheets = new List<SheetRef>();
            public List<string> SST = new List<string>();
            public XStyles Styles = new XStyles();
            List<Color> theme = new List<Color>();

            public static Reader Open(string path)
            {
                var r = new Reader();
                r.Path = path;
                r.data = ReadAllBytesShared(path);
                r.zip = new ZipArchive(new MemoryStream(r.data), ZipArchiveMode.Read);
                r.LoadWorkbook();
                r.LoadTheme();
                r.LoadStyles();
                r.LoadSST();
                return r;
            }

            public ZipArchiveEntry Entry(string part)
            {
                var e = zip.GetEntry(part);
                if (e == null) e = zip.Entries.FirstOrDefault(x => string.Equals(x.FullName.Replace('\\', '/'), part, StringComparison.OrdinalIgnoreCase));
                return e;
            }

            XDocument LoadX(string part)
            {
                var e = Entry(part);
                if (e == null) return null;
                using (var s = e.Open()) return XDocument.Load(s);
            }

            void LoadWorkbook()
            {
                var wb = LoadX("xl/workbook.xml");
                var rels = LoadX("xl/_rels/workbook.xml.rels");
                var map = new Dictionary<string, string>();
                if (rels != null)
                    foreach (var rel in rels.Root.Elements(NSPR + "Relationship"))
                    {
                        string t = (string)rel.Attribute("Target") ?? "";
                        t = t.Replace('\\', '/');
                        if (t.StartsWith("/")) t = t.Substring(1); else t = "xl/" + t;
                        map[(string)rel.Attribute("Id")] = t;
                    }
                foreach (var s in wb.Root.Element(NS + "sheets").Elements(NS + "sheet"))
                {
                    string id = (string)s.Attribute(NSR + "id");
                    string part;
                    if (id != null && map.TryGetValue(id, out part))
                        Sheets.Add(new SheetRef { Name = (string)s.Attribute("name"), Part = part });
                }
            }

            void LoadTheme()
            {
                var t = LoadX("xl/theme/theme1.xml");
                if (t == null) return;
                var cs = t.Descendants(NSA + "clrScheme").FirstOrDefault();
                if (cs == null) return;
                var list = new List<Color>();
                foreach (var el in cs.Elements())
                {
                    var c = el.Elements().FirstOrDefault();
                    string hex = null;
                    if (c != null) hex = (string)c.Attribute("val");
                    if (c != null && c.Name.LocalName == "sysClr") hex = (string)c.Attribute("lastClr") ?? hex;
                    list.Add(ParseHex(hex, Color.Black));
                }
                // Excel 的 theme index: 0=lt1 1=dk1 2=lt2 3=dk2 其餘照順序
                if (list.Count >= 4)
                {
                    var t0 = list[0]; list[0] = list[1]; list[1] = t0;
                    var t2 = list[2]; list[2] = list[3]; list[3] = t2;
                }
                theme = list;
            }

            static Color ParseHex(string hex, Color def)
            {
                if (string.IsNullOrEmpty(hex)) return def;
                if (hex.Length == 8) hex = hex.Substring(2);
                if (hex.Length != 6) return def;
                try { return Color.FromArgb(Convert.ToInt32(hex.Substring(0, 2), 16), Convert.ToInt32(hex.Substring(2, 2), 16), Convert.ToInt32(hex.Substring(4, 2), 16)); }
                catch { return def; }
            }

            public Color? ParseColor(XElement c)
            {
                if (c == null) return null;
                Color col;
                var rgb = (string)c.Attribute("rgb");
                var th = (string)c.Attribute("theme");
                var ix = (string)c.Attribute("indexed");
                if (rgb != null) col = ParseHex(rgb, Color.Black);
                else if (th != null)
                {
                    int ti = int.Parse(th);
                    col = ti < theme.Count ? theme[ti] : (ti == 0 ? Color.White : Color.Black);
                }
                else if (ix != null)
                {
                    int ii = int.Parse(ix);
                    if (ii < Indexed.Length) col = ParseHex(Indexed[ii], Color.Black);
                    else if (ii == 65) col = Color.White;
                    else col = Color.Black;
                }
                else if ((string)c.Attribute("auto") == "1") col = Color.Black;
                else return null;
                var tint = (string)c.Attribute("tint");
                if (tint != null)
                {
                    double t;
                    if (double.TryParse(tint, NumberStyles.Float, CultureInfo.InvariantCulture, out t)) col = ApplyTint(col, t);
                }
                return col;
            }

            static Color ApplyTint(Color c, double tint)
            {
                double r = c.R / 255.0, g = c.G / 255.0, b = c.B / 255.0;
                double max = Math.Max(r, Math.Max(g, b)), min = Math.Min(r, Math.Min(g, b));
                double h = 0, s, l = (max + min) / 2;
                if (max == min) { s = 0; }
                else
                {
                    double d = max - min;
                    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
                    if (max == r) h = (g - b) / d + (g < b ? 6 : 0);
                    else if (max == g) h = (b - r) / d + 2;
                    else h = (r - g) / d + 4;
                    h /= 6;
                }
                if (tint < 0) l = l * (1 + tint); else l = l * (1 - tint) + tint;
                Func<double, double, double, double> hue = (p, q, t) =>
                {
                    if (t < 0) t += 1; if (t > 1) t -= 1;
                    if (t < 1.0 / 6) return p + (q - p) * 6 * t;
                    if (t < 0.5) return q;
                    if (t < 2.0 / 3) return p + (q - p) * (2.0 / 3 - t) * 6;
                    return p;
                };
                if (s == 0) { r = g = b = l; }
                else
                {
                    double q = l < 0.5 ? l * (1 + s) : l + s - l * s;
                    double p = 2 * l - q;
                    r = hue(p, q, h + 1.0 / 3); g = hue(p, q, h); b = hue(p, q, h - 1.0 / 3);
                }
                return Color.FromArgb((int)Math.Round(r * 255), (int)Math.Round(g * 255), (int)Math.Round(b * 255));
            }

            void LoadStyles()
            {
                var st = LoadX("xl/styles.xml");
                if (st == null) { Styles.Xfs.Add(new XXf()); Styles.Fonts.Add(new XFont()); return; }
                var root = st.Root;
                var nf = root.Element(NS + "numFmts");
                if (nf != null)
                    foreach (var n in nf.Elements(NS + "numFmt"))
                        Styles.NumFmts[(int)n.Attribute("numFmtId")] = (string)n.Attribute("formatCode");
                var fonts = root.Element(NS + "fonts");
                if (fonts != null)
                    foreach (var f in fonts.Elements(NS + "font"))
                    {
                        var xf = new XFont();
                        var nm = f.Element(NS + "name"); if (nm != null) xf.Name = (string)nm.Attribute("val") ?? xf.Name;
                        var sz = f.Element(NS + "sz");
                        float fs;
                        if (sz != null && float.TryParse((string)sz.Attribute("val"), NumberStyles.Float, CultureInfo.InvariantCulture, out fs)) xf.Size = fs;
                        var b = f.Element(NS + "b"); xf.Bold = b != null && (string)b.Attribute("val") != "0" && (string)b.Attribute("val") != "false";
                        var i = f.Element(NS + "i"); xf.Italic = i != null && (string)i.Attribute("val") != "0";
                        var c = ParseColor(f.Element(NS + "color"));
                        if (c.HasValue) xf.Color = c.Value;
                        Styles.Fonts.Add(xf);
                    }
                var fills = root.Element(NS + "fills");
                if (fills != null)
                    foreach (var f in fills.Elements(NS + "fill"))
                    {
                        var p = f.Element(NS + "patternFill");
                        Color? col = null;
                        if (p != null)
                        {
                            string pt = (string)p.Attribute("patternType") ?? "";
                            if (pt != "" && pt != "none") col = ParseColor(p.Element(NS + "fgColor")) ?? ParseColor(p.Element(NS + "bgColor"));
                        }
                        else
                        {
                            var g = f.Element(NS + "gradientFill");
                            if (g != null) { var s0 = g.Descendants(NS + "color").FirstOrDefault(); col = ParseColor(s0); }
                        }
                        Styles.Fills.Add(col);
                    }
                var xfs = root.Element(NS + "cellXfs");
                if (xfs != null)
                    foreach (var x in xfs.Elements(NS + "xf"))
                    {
                        var o = new XXf
                        {
                            NumFmtId = (int?)x.Attribute("numFmtId") ?? 0,
                            FontId = (int?)x.Attribute("fontId") ?? 0,
                            FillId = (int?)x.Attribute("fillId") ?? 0,
                        };
                        var al = x.Element(NS + "alignment");
                        if (al != null)
                        {
                            o.Wrap = (string)al.Attribute("wrapText") == "1" || (string)al.Attribute("wrapText") == "true";
                            o.HAlign = (string)al.Attribute("horizontal") ?? "";
                            o.VAlign = (string)al.Attribute("vertical") ?? "";
                        }
                        Styles.Xfs.Add(o);
                    }
                if (Styles.Xfs.Count == 0) Styles.Xfs.Add(new XXf());
                if (Styles.Fonts.Count == 0) Styles.Fonts.Add(new XFont());
            }

            void LoadSST()
            {
                var e = Entry("xl/sharedStrings.xml");
                if (e == null) return;
                using (var s = e.Open())
                using (var r = XmlReader.Create(s, new XmlReaderSettings { IgnoreWhitespace = false, DtdProcessing = DtdProcessing.Ignore }))
                {
                    StringBuilder sb = null;
                    int phon = 0;
                    bool skipRead = false;
                    while (skipRead || r.Read())
                    {
                        skipRead = false;
                        if (r.NodeType == XmlNodeType.Element)
                        {
                            if (r.LocalName == "si") { sb = new StringBuilder(); if (r.IsEmptyElement) { SST.Add(""); sb = null; } }
                            else if (r.LocalName == "rPh" && !r.IsEmptyElement) phon++;
                            else if (r.LocalName == "t" && sb != null && phon == 0 && !r.IsEmptyElement) { sb.Append(r.ReadElementContentAsString()); skipRead = true; }
                        }
                        else if (r.NodeType == XmlNodeType.EndElement)
                        {
                            if (r.LocalName == "rPh") phon--;
                            else if (r.LocalName == "si" && sb != null) { SST.Add(sb.ToString()); sb = null; }
                        }
                    }
                }
            }

            public SheetRef FindSheet(string name)
            {
                return Sheets.FirstOrDefault(s => s.Name == name) ?? Sheets.FirstOrDefault(s => string.Equals(s.Name.Trim(), name.Trim(), StringComparison.OrdinalIgnoreCase));
            }

            public XSheet ReadSheet(string name, int maxRows = int.MaxValue)
            {
                var sr = FindSheet(name);
                if (sr == null) return null;
                var e = Entry(sr.Part);
                var sh = new XSheet { Name = sr.Name };
                if (e == null) return sh;
                using (var s = e.Open())
                using (var r = XmlReader.Create(s, new XmlReaderSettings { IgnoreWhitespace = true, DtdProcessing = DtdProcessing.Ignore }))
                {
                    XRow row = null;
                    int autoRow = 0;
                    var vals = new List<KeyValuePair<int, string>>();
                    var styles = new List<KeyValuePair<int, int>>();
                    var forms = new List<int>();
                    while (r.Read())
                    {
                        if (r.NodeType == XmlNodeType.Element)
                        {
                            switch (r.LocalName)
                            {
                                case "sheetFormatPr":
                                    {
                                        double d;
                                        if (double.TryParse(r.GetAttribute("defaultColWidth"), NumberStyles.Float, CultureInfo.InvariantCulture, out d)) sh.DefaultColWidth = d;
                                        else if (double.TryParse(r.GetAttribute("baseColWidth"), NumberStyles.Float, CultureInfo.InvariantCulture, out d)) sh.DefaultColWidth = d + 0.7;
                                        if (double.TryParse(r.GetAttribute("defaultRowHeight"), NumberStyles.Float, CultureInfo.InvariantCulture, out d)) sh.DefaultRowHeight = d;
                                        break;
                                    }
                                case "col":
                                    {
                                        int mn = int.Parse(r.GetAttribute("min")), mx = int.Parse(r.GetAttribute("max"));
                                        double w; bool hasW = double.TryParse(r.GetAttribute("width"), NumberStyles.Float, CultureInfo.InvariantCulture, out w);
                                        bool hid = r.GetAttribute("hidden") == "1" || r.GetAttribute("hidden") == "true";
                                        string stl = r.GetAttribute("style");
                                        for (int c = mn; c <= Math.Min(mx, 400); c++)
                                        {
                                            if (hasW) sh.ColWidth[c] = w;
                                            if (hid) sh.HiddenCols.Add(c);
                                            if (stl != null) sh.ColStyle[c] = int.Parse(stl);
                                        }
                                        break;
                                    }
                                case "row":
                                    {
                                        if (sh.Rows.Count >= maxRows) return sh;
                                        row = new XRow();
                                        string ra = r.GetAttribute("r");
                                        row.R = ra != null ? int.Parse(ra) : autoRow + 1;
                                        autoRow = row.R;
                                        float ht;
                                        if (float.TryParse(r.GetAttribute("ht"), NumberStyles.Float, CultureInfo.InvariantCulture, out ht)) row.Ht = ht;
                                        vals.Clear(); styles.Clear(); forms.Clear();
                                        if (r.IsEmptyElement) { FinishRow(sh, row, vals, styles, forms); row = null; }
                                        break;
                                    }
                                case "c":
                                    if (row != null) ReadCell(r, row, vals, styles, forms, sh);
                                    break;
                            }
                        }
                        else if (r.NodeType == XmlNodeType.EndElement && r.LocalName == "row" && row != null)
                        {
                            FinishRow(sh, row, vals, styles, forms);
                            row = null;
                        }
                    }
                }
                return sh;
            }

            int lastCol;
            void ReadCell(XmlReader r, XRow row, List<KeyValuePair<int, string>> vals, List<KeyValuePair<int, int>> styles, List<int> forms, XSheet sh)
            {
                string rf = r.GetAttribute("r");
                int col, rr;
                if (rf != null) SplitRef(rf, out col, out rr); else col = (vals.Count == 0 && styles.Count == 0 ? 0 : lastCol) + 1;
                lastCol = col;
                string t = r.GetAttribute("t") ?? "n";
                int s = 0; string sa = r.GetAttribute("s"); if (sa != null) int.TryParse(sa, out s);
                styles.Add(new KeyValuePair<int, int>(col, s));
                if (r.IsEmptyElement) return;
                string v = null; bool isF = false;
                StringBuilder inl = null;
                int depth = r.Depth;
                while (r.Read())
                {
                    if (r.NodeType == XmlNodeType.EndElement && r.Depth == depth) break;
                    if (r.NodeType != XmlNodeType.Element) continue;
                    if (r.LocalName == "v" && !r.IsEmptyElement) v = r.ReadElementContentAsString();
                    else if (r.LocalName == "f") { isF = true; }
                    else if (r.LocalName == "t" && !r.IsEmptyElement) { if (inl == null) inl = new StringBuilder(); inl.Append(r.ReadElementContentAsString()); }
                    if (r.NodeType == XmlNodeType.EndElement && r.Depth == depth) break;
                }
                string text = null;
                switch (t)
                {
                    case "s":
                        int idx; if (v != null && int.TryParse(v, out idx) && idx < SST.Count) text = SST[idx];
                        break;
                    case "inlineStr": text = inl != null ? inl.ToString() : ""; break;
                    case "str": case "e": text = v; break;
                    case "b": text = v == "1" ? "TRUE" : "FALSE"; break;
                    default:
                        if (v != null)
                        {
                            double d;
                            if (double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                            {
                                if (Styles.IsDate(s) && d > 0 && d < 2958465)
                                {
                                    try { text = DateTime.FromOADate(d).ToString("yyyy/MM/dd", CultureInfo.InvariantCulture); }
                                    catch { text = v; }
                                }
                                else text = FormatNum(d);
                            }
                            else text = v;
                        }
                        break;
                }
                if (isF) forms.Add(col);
                if (text != null) vals.Add(new KeyValuePair<int, string>(col, text));
            }

            static void FinishRow(XSheet sh, XRow row, List<KeyValuePair<int, string>> vals, List<KeyValuePair<int, int>> styles, List<int> forms)
            {
                int mx = 0;
                foreach (var kv in vals) mx = Math.Max(mx, kv.Key);
                foreach (var kv in styles) mx = Math.Max(mx, kv.Key);
                row.V = new string[mx + 1]; row.S = new int[mx + 1]; row.F = new bool[mx + 1];
                foreach (var kv in vals) row.V[kv.Key] = kv.Value;
                foreach (var kv in styles) row.S[kv.Key] = kv.Value;
                foreach (var c in forms) row.F[c] = true;
                sh.Rows[row.R] = row;
                sh.MaxRow = Math.Max(sh.MaxRow, row.R);
                sh.MaxCol = Math.Max(sh.MaxCol, mx);
            }
        }

        public static string FormatNum(double d)
        {
            double r = Math.Round(d, 10);
            return r.ToString("0.##########", CultureInfo.InvariantCulture);
        }

        // ---------------------------------------------------------------- writing
        public class CellEdit
        {
            public int Row, Col;
            public int Kind; // 0 清空 1 文字 2 數字 3 公式後面接 Text (例如 +2)；不是公式就寫 Num
            public string DateFormat;    // 例如 yyyy-mm-dd (A1A2)；空白 = yyyy/mm/dd
            public string Text;
            public double Num;
            public bool AsDate;
            public string FontArgb;     // 例如 FFFF0000 = 紅字
            public int? BaseStyle;       // 新儲存格要沿用的樣式
            public static CellEdit Blank(int r, int c) { return new CellEdit { Row = r, Col = c, Kind = 0 }; }
            public static CellEdit Str(int r, int c, string s) { return new CellEdit { Row = r, Col = c, Kind = 1, Text = s }; }
            public static CellEdit Number(int r, int c, double d) { return new CellEdit { Row = r, Col = c, Kind = 2, Num = d }; }
            public static CellEdit Date(int r, int c, DateTime d) { return new CellEdit { Row = r, Col = c, Kind = 2, Num = d.ToOADate(), AsDate = true }; }
            // 自動判斷：數字 → 數字；yyyy/MM/dd → 日期；其他 → 文字
            public static CellEdit Auto(int r, int c, string s, bool dateIfPossible)
            {
                s = s ?? "";
                if (s.Trim() == "") return Blank(r, c);
                DateTime dt;
                if (dateIfPossible && Rules.TryParseDate(s, out dt)) return Date(r, c, dt);
                double d;
                if (!dateIfPossible && Regex.IsMatch(s.Trim(), @"^-?\d+(\.\d+)?$") && double.TryParse(s.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                    return Number(r, c, d);
                return Str(r, c, s);
            }
        }

        public class WriteResult
        {
            public int Written;
            public List<string> SkippedFormula = new List<string>();
        }

        class StyleBook
        {
            public XDocument Doc;
            public bool Changed;
            XElement cellXfs, fonts, numFmts;
            Dictionary<string, int> cache = new Dictionary<string, int>();
            public StyleBook(XDocument d)
            {
                Doc = d;
                var root = d.Root;
                cellXfs = root.Element(NS + "cellXfs");
                fonts = root.Element(NS + "fonts");
                numFmts = root.Element(NS + "numFmts");
            }
            List<XElement> Xfs() { return cellXfs.Elements(NS + "xf").ToList(); }

            public int Resolve(int baseXf, CellEdit e)
            {
                int s = baseXf < 0 ? 0 : baseXf;
                if (cellXfs == null || fonts == null) return s;
                if (e.Kind == 2 && e.AsDate) s = EnsureDate(s, e.DateFormat ?? "yyyy/mm/dd");
                if (e.FontArgb != null) s = EnsureFontColor(s, e.FontArgb);
                return s;
            }

            int EnsureDate(int xfIdx, string fmt)
            {
                var xfs = Xfs();
                if (xfIdx >= xfs.Count) xfIdx = 0;
                int nid = (int?)xfs[xfIdx].Attribute("numFmtId") ?? 0;
                string code = null;
                if (numFmts != null)
                {
                    var f = numFmts.Elements(NS + "numFmt").FirstOrDefault(x => (int)x.Attribute("numFmtId") == nid);
                    if (f != null) code = (string)f.Attribute("formatCode");
                }
                if (IsDateFormat(nid, code)) return xfIdx;
                string key = "d" + xfIdx + fmt;
                int cached; if (cache.TryGetValue(key, out cached)) return cached;
                if (numFmts == null)
                {
                    numFmts = new XElement(NS + "numFmts", new XAttribute("count", 0));
                    Doc.Root.AddFirst(numFmts);
                }
                var exist = numFmts.Elements(NS + "numFmt").FirstOrDefault(x => (string)x.Attribute("formatCode") == fmt);
                int fid;
                if (exist != null) fid = (int)exist.Attribute("numFmtId");
                else
                {
                    fid = Math.Max(176, numFmts.Elements(NS + "numFmt").Select(x => (int)x.Attribute("numFmtId")).DefaultIfEmpty(0).Max() + 1);
                    numFmts.Add(new XElement(NS + "numFmt", new XAttribute("numFmtId", fid), new XAttribute("formatCode", fmt)));
                    numFmts.SetAttributeValue("count", numFmts.Elements(NS + "numFmt").Count());
                }
                var clone = new XElement(xfs[xfIdx]);
                clone.SetAttributeValue("numFmtId", fid);
                clone.SetAttributeValue("applyNumberFormat", "1");
                cellXfs.Add(clone);
                cellXfs.SetAttributeValue("count", cellXfs.Elements(NS + "xf").Count());
                Changed = true;
                int ni = cellXfs.Elements(NS + "xf").Count() - 1;
                cache[key] = ni;
                return ni;
            }

            int EnsureFontColor(int xfIdx, string argb)
            {
                var xfs = Xfs();
                if (xfIdx >= xfs.Count) xfIdx = 0;
                int fontId = (int?)xfs[xfIdx].Attribute("fontId") ?? 0;
                var fl = fonts.Elements(NS + "font").ToList();
                if (fontId >= fl.Count) fontId = 0;
                var col = fl[fontId].Element(NS + "color");
                if (col != null && string.Equals((string)col.Attribute("rgb"), argb, StringComparison.OrdinalIgnoreCase)) return xfIdx;
                string key = "f" + xfIdx + argb;
                int cached; if (cache.TryGetValue(key, out cached)) return cached;
                var nf = new XElement(fl[fontId]);
                var oc = nf.Element(NS + "color"); if (oc != null) oc.Remove();
                var newc = new XElement(NS + "color", new XAttribute("rgb", argb));
                var anchor = nf.Element(NS + "name") ?? nf.Element(NS + "family") ?? nf.Element(NS + "charset") ?? nf.Element(NS + "scheme");
                if (anchor != null) anchor.AddBeforeSelf(newc); else nf.Add(newc);
                fonts.Add(nf);
                fonts.SetAttributeValue("count", fonts.Elements(NS + "font").Count());
                int newFont = fonts.Elements(NS + "font").Count() - 1;
                var clone = new XElement(xfs[xfIdx]);
                clone.SetAttributeValue("fontId", newFont);
                clone.SetAttributeValue("applyFont", "1");
                cellXfs.Add(clone);
                cellXfs.SetAttributeValue("count", cellXfs.Elements(NS + "xf").Count());
                Changed = true;
                int ni = cellXfs.Elements(NS + "xf").Count() - 1;
                cache[key] = ni;
                return ni;
            }

            public string Serialize()
            {
                var sb = new StringBuilder();
                sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n");
                sb.Append(Doc.Root.ToString(SaveOptions.DisableFormatting));
                return sb.ToString();
            }
        }

        static string ReadEntryText(ZipArchive z, string part)
        {
            var e = z.GetEntry(part);
            if (e == null) return null;
            using (var s = e.Open())
            using (var r = new StreamReader(s, new UTF8Encoding(false), true))
                return r.ReadToEnd();
        }

        static string Esc(string s)
        {
            var sb = new StringBuilder(s.Length + 8);
            foreach (char ch in s)
            {
                switch (ch)
                {
                    case '&': sb.Append("&amp;"); break;
                    case '<': sb.Append("&lt;"); break;
                    case '>': sb.Append("&gt;"); break;
                    case '"': sb.Append("&quot;"); break;
                    default:
                        if (ch < 0x20 && ch != '\t' && ch != '\n' && ch != '\r') break;
                        sb.Append(ch); break;
                }
            }
            return sb.ToString();
        }

        static readonly Regex CellRx = new Regex(@"<c\b[^>]*?(?:/>|>.*?</c>)", RegexOptions.Singleline | RegexOptions.Compiled);
        static readonly Regex AttrR = new Regex(@"\sr=""([A-Z]+)(\d+)""", RegexOptions.Compiled);
        static readonly Regex AttrS = new Regex(@"\ss=""(\d+)""", RegexOptions.Compiled);

        /// <summary>直接把儲存格改寫進 xlsx (第一次寫入前備份)。</summary>
        public static WriteResult Apply(string path, string sheetName, List<CellEdit> edits, bool fullCalcOnLoad = false, Dictionary<int, int> colStyles = null)
        {
            var res = new WriteResult();
            if (edits == null || edits.Count == 0) return res;
            EnsureWritable(path);
            Backup.EnsureOriginal(path);

            byte[] data = ReadAllBytesShared(path);
            var outMs = new MemoryStream();
            using (var src = new ZipArchive(new MemoryStream(data), ZipArchiveMode.Read))
            {
                // 找到工作表的 part
                var wbx = XDocument.Parse(ReadEntryText(src, "xl/workbook.xml"));
                var relx = XDocument.Parse(ReadEntryText(src, "xl/_rels/workbook.xml.rels"));
                string part = null;
                foreach (var s in wbx.Root.Element(NS + "sheets").Elements(NS + "sheet"))
                {
                    if ((string)s.Attribute("name") != sheetName) continue;
                    string id = (string)s.Attribute(NSR + "id");
                    foreach (var rel in relx.Root.Elements(NSPR + "Relationship"))
                        if ((string)rel.Attribute("Id") == id)
                        {
                            string t = ((string)rel.Attribute("Target")).Replace('\\', '/');
                            part = t.StartsWith("/") ? t.Substring(1) : "xl/" + t;
                        }
                }
                if (part == null) throw new Exception("找不到工作表：" + sheetName);

                var styleDoc = XDocument.Parse(ReadEntryText(src, "xl/styles.xml"));
                var sb = new StyleBook(styleDoc);
                string sheetXml = ReadEntryText(src, part);
                string newSheet = PatchSheet(sheetXml, edits, sb, res, colStyles);

                string wbText = null;
                if (fullCalcOnLoad)
                {
                    wbText = ReadEntryText(src, "xl/workbook.xml");
                    var m = Regex.Match(wbText, @"<calcPr\b[^>]*?/?>");
                    if (m.Success && !m.Value.Contains("fullCalcOnLoad"))
                    {
                        string nv = m.Value.EndsWith("/>") ? m.Value.Substring(0, m.Value.Length - 2) + " fullCalcOnLoad=\"1\"/>" : m.Value.Substring(0, m.Value.Length - 1) + " fullCalcOnLoad=\"1\">";
                        wbText = wbText.Substring(0, m.Index) + nv + wbText.Substring(m.Index + m.Length);
                    }
                    else wbText = null;
                }

                using (var dst = new ZipArchive(outMs, ZipArchiveMode.Create, true))
                {
                    foreach (var e in src.Entries)
                    {
                        var ne = dst.CreateEntry(e.FullName, CompressionLevel.Optimal);
                        ne.LastWriteTime = e.LastWriteTime;
                        using (var os = ne.Open())
                        {
                            string replaced = null;
                            if (e.FullName == part) replaced = newSheet;
                            else if (e.FullName == "xl/styles.xml" && sb.Changed) replaced = sb.Serialize();
                            else if (e.FullName == "xl/workbook.xml" && wbText != null) replaced = wbText;
                            if (replaced != null)
                            {
                                var bytes = new UTF8Encoding(false).GetBytes(replaced);
                                os.Write(bytes, 0, bytes.Length);
                            }
                            else using (var es = e.Open()) es.CopyTo(os);
                        }
                    }
                }
            }
            // 寫到暫存檔再取代，避免寫一半壞掉
            string tmp = path + ".sgtmp";
            File.WriteAllBytes(tmp, outMs.ToArray());
            try
            {
                File.Copy(tmp, path, true);
            }
            catch (IOException) { File.Delete(tmp); throw new XlsxLockedException(path); }
            File.Delete(tmp);
            return res;
        }

        static string PatchSheet(string xml, List<CellEdit> edits, StyleBook sb, WriteResult res, Dictionary<int, int> colStyles)
        {
            var byRow = edits.GroupBy(e => e.Row).ToDictionary(g => g.Key, g => g.ToList());
            var targets = new SortedSet<int>(byRow.Keys);
            var outSb = new StringBuilder(xml.Length + 4096);
            int sdStart = xml.IndexOf("<sheetData", StringComparison.Ordinal);
            if (sdStart < 0) throw new Exception("工作表格式無法辨識 (沒有 sheetData)");
            int sdTagEnd = xml.IndexOf('>', sdStart);
            bool sdEmpty = xml[sdTagEnd - 1] == '/';
            int cursor;
            if (sdEmpty)
            {
                outSb.Append(xml, 0, sdStart);
                outSb.Append("<sheetData>");
                foreach (var r in targets) outSb.Append(NewRow(r, byRow[r], sb, res, colStyles));
                outSb.Append("</sheetData>");
                outSb.Append(xml, sdTagEnd + 1, xml.Length - sdTagEnd - 1);
                return outSb.ToString();
            }
            int sdEnd = xml.IndexOf("</sheetData>", sdTagEnd, StringComparison.Ordinal);
            cursor = 0;
            int pos = sdTagEnd + 1;
            var done = new HashSet<int>();
            while (true)
            {
                int rs = xml.IndexOf("<row ", pos, StringComparison.Ordinal);
                if (rs < 0 || rs > sdEnd) break;
                int tagEnd = xml.IndexOf('>', rs);
                string tag = xml.Substring(rs, tagEnd - rs + 1);
                var m = Regex.Match(tag, @"\sr=""(\d+)""");
                int rnum = m.Success ? int.Parse(m.Groups[1].Value) : -1;
                // 插入缺少的列 (在比它大的列之前)
                if (rnum > 0)
                    foreach (var t in targets.Where(t => t < rnum && !done.Contains(t)).ToList())
                    {
                        outSb.Append(xml, cursor, rs - cursor); cursor = rs;
                        outSb.Append(NewRow(t, byRow[t], sb, res, colStyles));
                        done.Add(t);
                    }
                if (rnum > 0 && byRow.ContainsKey(rnum) && !done.Contains(rnum))
                {
                    int rowEnd;
                    string rowXml;
                    if (tag.EndsWith("/>")) { rowEnd = tagEnd + 1; rowXml = tag; }
                    else { rowEnd = xml.IndexOf("</row>", tagEnd, StringComparison.Ordinal) + 6; rowXml = xml.Substring(rs, rowEnd - rs); }
                    outSb.Append(xml, cursor, rs - cursor);
                    outSb.Append(PatchRow(rowXml, rnum, byRow[rnum], sb, res, colStyles));
                    cursor = rowEnd;
                    done.Add(rnum);
                    pos = rowEnd;
                }
                else pos = tagEnd + 1;
            }
            // 剩下的列放在 sheetData 最後
            outSb.Append(xml, cursor, sdEnd - cursor);
            foreach (var t in targets.Where(t => !done.Contains(t))) outSb.Append(NewRow(t, byRow[t], sb, res, colStyles));
            outSb.Append(xml, sdEnd, xml.Length - sdEnd);
            return outSb.ToString();
        }

        static string NewRow(int r, List<CellEdit> edits, StyleBook sb, WriteResult res, Dictionary<int, int> colStyles)
        {
            return PatchRow("<row r=\"" + r + "\"/>", r, edits, sb, res, colStyles);
        }

        static string PatchRow(string rowXml, int rnum, List<CellEdit> edits, StyleBook sb, WriteResult res, Dictionary<int, int> colStyles)
        {
            int te = rowXml.IndexOf('>');
            string tag = rowXml.Substring(0, te + 1);
            bool selfClose = tag.EndsWith("/>");
            string inner = selfClose ? "" : rowXml.Substring(te + 1, rowXml.Length - (te + 1) - 6);
            if (selfClose) tag = tag.Substring(0, tag.Length - 2).TrimEnd() + ">";
            var cells = new List<KeyValuePair<int, string>>();
            int last = 0;
            var extra = new StringBuilder();
            foreach (Match m in CellRx.Matches(inner))
            {
                if (m.Index > last) extra.Append(inner, last, m.Index - last);
                last = m.Index + m.Length;
                var rm = AttrR.Match(m.Value.Substring(0, m.Value.IndexOf('>') + 1));
                int col = rm.Success ? ColIndex(rm.Groups[1].Value) : 0;
                cells.Add(new KeyValuePair<int, string>(col, m.Value));
            }
            string trailing = inner.Substring(last);
            bool inserted = false;
            foreach (var e in edits)
            {
                int idx = cells.FindIndex(k => k.Key == e.Col);
                int baseS = -1;
                if (idx >= 0)
                {
                    string old = cells[idx].Value;
                    bool isF = old.Contains("<f>") || old.Contains("<f ") || old.Contains("<f/>");
                    if (isF && e.Kind == 3)
                    {
                        // 公式後面接 +n / -n (共用公式改不了 → 跳過)
                        var fm = Regex.Match(old, @"<f>(.*?)</f>", RegexOptions.Singleline);
                        if (!fm.Success) { res.SkippedFormula.Add(ColName(e.Col) + rnum); continue; }
                        var sm0 = AttrS.Match(old.Substring(0, old.IndexOf('>') + 1));
                        string sA = sm0.Success ? " s=\"" + sm0.Groups[1].Value + "\"" : "";
                        cells[idx] = new KeyValuePair<int, string>(e.Col, "<c r=\"" + ColName(e.Col) + rnum + "\"" + sA + "><f>" + fm.Groups[1].Value + Esc(e.Text) + "</f></c>");
                        res.Written++;
                        continue;
                    }
                    if (isF)
                    {
                        res.SkippedFormula.Add(ColName(e.Col) + rnum);
                        continue;
                    }
                    var sm = AttrS.Match(old.Substring(0, old.IndexOf('>') + 1));
                    if (sm.Success) baseS = int.Parse(sm.Groups[1].Value);
                }
                else
                {
                    int cs;
                    if (e.BaseStyle.HasValue) baseS = e.BaseStyle.Value;
                    else if (colStyles != null && colStyles.TryGetValue(e.Col, out cs)) baseS = cs;
                    else
                    {
                        var rsm = Regex.Match(tag, @"\ss=""(\d+)""");
                        if (rsm.Success && tag.Contains("customFormat=\"1\"")) baseS = int.Parse(rsm.Groups[1].Value);
                    }
                }
                if (idx < 0 && e.BaseStyle.HasValue) baseS = e.BaseStyle.Value;
                int s = (e.FontArgb != null || e.AsDate) ? sb.Resolve(baseS, e) : baseS;
                string refs = ColName(e.Col) + rnum;
                string sAttr = s > 0 ? " s=\"" + s + "\"" : "";
                string nc;
                if (e.Kind == 0) nc = "<c r=\"" + refs + "\"" + sAttr + "/>";
                else if (e.Kind == 2 || e.Kind == 3) nc = "<c r=\"" + refs + "\"" + sAttr + "><v>" + e.Num.ToString("R", CultureInfo.InvariantCulture) + "</v></c>";
                else nc = "<c r=\"" + refs + "\"" + sAttr + " t=\"inlineStr\"><is><t xml:space=\"preserve\">" + Esc(e.Text ?? "") + "</t></is></c>";
                if (idx >= 0) cells[idx] = new KeyValuePair<int, string>(e.Col, nc);
                else
                {
                    int ins = cells.FindIndex(k => k.Key > e.Col);
                    if (ins < 0) cells.Add(new KeyValuePair<int, string>(e.Col, nc)); else cells.Insert(ins, new KeyValuePair<int, string>(e.Col, nc));
                    inserted = true;
                }
                res.Written++;
            }
            if (inserted) tag = Regex.Replace(tag, @"\sspans=""[^""]*""", "");
            var o = new StringBuilder();
            o.Append(tag);
            o.Append(extra);
            foreach (var c in cells) o.Append(c.Value);
            o.Append(trailing);
            o.Append("</row>");
            return o.ToString();
        }
    }

    public static class Backup
    {
        public const string Folder = "SG Book填表工具 備份";
        public static void EnsureOriginal(string path)
        {
            try
            {
                string dir = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(path)), Folder);
                Directory.CreateDirectory(dir);
                string dst = Path.Combine(dir, Path.GetFileNameWithoutExtension(path) + "_原始檔" + Path.GetExtension(path));
                if (!File.Exists(dst)) File.WriteAllBytes(dst, Xlsx.ReadAllBytesShared(path));
            }
            catch (Exception ex) { throw new Exception("建立備份失敗：" + ex.Message); }
        }
    }
}
