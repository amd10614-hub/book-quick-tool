// SG Book填表工具 - 主視窗
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace SGFill
{
    public class MainForm : Form
    {
        public const string VersionNumber = "1.7.3";
        public const string Version = "v" + VersionNumber;

        public const string AppName = "SG Book填表工具";
        static readonly Color CardEmpty = Theme.Sand;        // 空的卡片
        static readonly Color CardFilled = Theme.TanLight;   // 已拖入檔案

        BookModel book;
        TumsInfo tums;
        UsageFile usage;
        SuppliedList supplied;
        int tpocIdx = -1;
        HashSet<int> portDone = new HashSet<int>();   // 這份 TUMs 已寫入的 PORT (索引)
        bool toolMode;
        bool busy;
        bool syncing;
        List<VmbGroup> shown = new List<VmbGroup>();
        HashSet<string> areaSel = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        Panel tabsHost, current;
        Panel pgMain, pgForm, pgInfo;
        List<RoundButton> tabBtns = new List<RoundButton>();
        FlowLayoutPanel topRight;
        ToolStripStatusLabel status;

        // 主頁
        Panel cardTums, cardBook, cardUsage;
        ComboBox cbScada, cbLoc, cbStick;
        RoundButton btnArea, btnFind, btnPrev, btnNext, btnOpen;
        TextBox txtGas, txtCol;
        Label lblTpoc, lblToolArea;
        TextBox txtPipe; Label lblPipe; RoundInput boxPipe; string pipeAuto = "";
        TextBox txtDept, txtTool, txtChamber, txtMCol, txtEqK, txtP, txtF, txtOdd, txtVDate, txtVendor, txtStatus;
        ComboBox txtSrc, txtDst;
        Label lblSrcInfo, lblDstInfo;
        CheckBox chkTee, chkPipe, chkAll;
        NumericUpDown numTee;
        FlowLayoutPanel teeBoxes;
        ListView lv;

        // 點位 / 表單
        Label lblUsageFile, lblFormTool;
        TextBox txtMail, txtNote1, txtNote2;
        RadioButton rbPre, rbMod, rbConf;
        TextBox txtUTool, txtUDate;
        UsagePlan usagePlan;
        ListView lvForm;
        List<FormItem> formItems = new List<FormItem>();

        // 更新資訊
        Panel cardBook2, cardSup;
        ListView lvSup;
        List<string[]> supRows = new List<string[]>();
        bool supFiltered;

        public MainForm(string[] startFiles = null)
        {
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            SuspendLayout();
            Text = AppName;
            BackColor = Theme.Bg;
            ForeColor = Theme.Brown;
            UiFont = PickFont();
            Font = new Font(UiFont, 9.5f);
            Icon = AppIcon();
            Size = new Size(1280, 900);
            MinimumSize = new Size(1000, 700);
            StartPosition = FormStartPosition.CenterScreen;
            KeyPreview = true;

            var ss = new StatusStrip { BackColor = Theme.Brown, SizingGrip = false, Padding = new Padding(8, 3, 8, 3) };
            status = new ToolStripStatusLabel("拖入 TUMs、Book、使用率 檔案開始。") { Spring = true, TextAlign = ContentAlignment.MiddleLeft, ForeColor = Theme.Sand };
            ss.Items.Add(status);
            verLabel = new ToolStripStatusLabel(Version) { ForeColor = Theme.Tan, ToolTipText = "點這裡檢查更新", IsLink = false };
            verLabel.Click += (s, e) => CheckUpdate(true);
            ss.ShowItemToolTips = true;
            ss.Items.Add(verLabel);

            // 分頁列 (圓角分頁按鈕) + 右上角按鈕
            var header = new TableLayoutPanel { Dock = DockStyle.Top, Height = 48, ColumnCount = 2, BackColor = Theme.Bg, Padding = new Padding(8, 8, 8, 2) };
            header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var tabFlow = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = Padding.Empty, BackColor = Theme.Bg };
            tabFlow.Controls.Add(new Label { Text = AppName, AutoSize = true, Font = new Font(Font.FontFamily, 12f, FontStyle.Bold), ForeColor = Theme.Brown, Margin = new Padding(2, 6, 16, 0) });
            tabsHost = new Panel { Dock = DockStyle.Fill, BackColor = Theme.Bg };
            pgMain = new Panel { Dock = DockStyle.Fill, BackColor = Theme.Bg };
            pgForm = new Panel { Dock = DockStyle.Fill, BackColor = Theme.Bg, Visible = false };
            pgInfo = new Panel { Dock = DockStyle.Fill, BackColor = Theme.Bg, Visible = false };
            tabsHost.Controls.AddRange(new Control[] { pgMain, pgForm, pgInfo });
            current = pgMain;
            foreach (var kv in new[] { new KeyValuePair<string, Panel>("篩選填寫", pgMain), new KeyValuePair<string, Panel>("點位 / 表單", pgForm), new KeyValuePair<string, Panel>("更新資訊", pgInfo) })
            {
                var pg = kv.Value;
                var tb = new RoundButton(BtnKind.Tab) { Text = kv.Key, AutoSize = true, Margin = new Padding(0, 0, 6, 0), Padding = new Padding(10, 0, 10, 0), Selected = pg == pgMain };
                tb.Click += (s, e) => SelectPage(pg);
                tabBtns.Add(tb);
                tabFlow.Controls.Add(tb);
            }
            BuildMain();
            BuildForm();
            BuildInfo();

            topRight = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, BackColor = Theme.Bg, WrapContents = false, Margin = Padding.Empty };
            topRight.Controls.Add(Btn("檢查 Area", (s, e) => CheckArea()));
            topRight.Controls.Add(Btn("檢查已移除機台", (s, e) => CheckRemoved()));
            topRight.Controls.Add(Btn("回饋", (s, e) => SendFeedback()));
            header.Controls.Add(tabFlow, 0, 0);
            header.Controls.Add(topRight, 1, 0);
            Controls.Add(tabsHost);
            Controls.Add(header);
            Controls.Add(ss);
            Shown += (s, e) =>
            {
                LoadSavedRecipients();
                if (startFiles != null && startFiles.Length > 0) DropMany(startFiles.Where(File.Exists).ToArray());
                Updater.CleanupOld();
                CheckUpdate(false);
            };
            ResumeLayout(true);
        }

        static string UiFont = "Microsoft JhengHei UI";

        /// <summary>視窗 / 工作列圖示 = exe 圖示 (內嵌的 app.ico，含 16~256 各尺寸)</summary>
        static Icon AppIcon()
        {
            try
            {
                using (var st = typeof(MainForm).Assembly.GetManifestResourceStream("app.ico"))
                    if (st != null) return new Icon(st);
            }
            catch { }
            try { return Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { return null; }
        }

        static string PickFont()
        {
            using (var fams = new System.Drawing.Text.InstalledFontCollection())
            {
                foreach (var n in new[] { "Microsoft JhengHei UI", "Microsoft JhengHei", "微軟正黑體", "PMingLiU", "Noto Sans CJK TC" })
                    if (fams.Families.Any(f => f.Name == n)) return n;
            }
            return SystemFonts.DefaultFont.Name;
        }

        void SelectPage(Panel pg)
        {
            current = pg;
            foreach (Control c in tabsHost.Controls) c.Visible = c == pg;
            for (int i = 0; i < tabBtns.Count; i++) { tabBtns[i].Selected = (i == 0 && pg == pgMain) || (i == 1 && pg == pgForm) || (i == 2 && pg == pgInfo); tabBtns[i].Invalidate(); }
            topRight.Visible = pg == pgMain;
            if (pg == pgForm) Recompare();
        }

        // ================================================================ 小工具
        RoundButton Btn(string text, EventHandler click, BtnKind kind = BtnKind.Normal)
        {
            var b = new RoundButton(kind) { Text = text, AutoSize = true, Padding = new Padding(4, 0, 4, 0), Margin = new Padding(3) };
            b.Click += click;
            return b;
        }

        static RoundInput Box(Control c, int width) { return new RoundInput(c, width); }

        static RoundPanel Section(string title, Control content)
        {
            var p = new RoundPanel { Dock = DockStyle.Fill, Padding = new Padding(12, 8, 12, 10), Radius = 12, Margin = new Padding(4) };
            var t = new Label { Text = title, Dock = DockStyle.Top, Height = 24, Font = new Font(UiFont, 10f, FontStyle.Bold), ForeColor = Theme.Brown, BackColor = Theme.Surface };
            content.Dock = DockStyle.Fill;
            p.Controls.Add(content); p.Controls.Add(t);
            return p;
        }

        static Label Lbl(string text, bool bold = false)
        {
            return new Label { Text = text, AutoSize = true, Margin = new Padding(8, 10, 2, 2), ForeColor = Theme.Brown, Font = bold ? new Font(UiFont, 9.5f, FontStyle.Bold) : null };
        }

        ToolStripStatusLabel verLabel;
        bool updating;

        /// <summary>檢查更新。manual = 使用者點版本號 (沒新版 / 連不到也會告訴他)；自動檢查失敗時不打擾。</summary>
        void CheckUpdate(bool manual)
        {
            if (updating) return;
            updating = true;
            if (manual) verLabel.Text = Version + " 檢查中…";
            System.Threading.ThreadPool.QueueUserWorkItem(_ =>
            {
                Updater.Info info = null; string err = null;
                try { info = Updater.Check(); } catch (Exception ex) { err = ex.Message; }
                try { BeginInvoke((Action)(() => UpdateFound(info, err, manual))); } catch { updating = false; }
            });
        }

        void UpdateFound(Updater.Info info, string err, bool manual)
        {
            verLabel.Text = Version;
            try
            {
                if (info == null)
                {
                    if (manual) Warn("連不到更新伺服器 (GitHub)，請稍後再試。\n\n" + err + "\n\n也可以手動到以下網址下載：\n" + Updater.Page);
                    return;
                }
                if (!Updater.Newer(info.Version, VersionNumber))
                {
                    if (manual) Info("目前已是最新版 " + Version + "。");
                    return;
                }
                verLabel.Text = Version + "  (有新版 v" + info.Version + ")";
                verLabel.ForeColor = Theme.Mix(Theme.Rose, Color.White, 0.35);
                if (busy)
                {
                    SetStatus("有新版 v" + info.Version + "，目前正在處理檔案，完成後點右下角版本號更新。");
                    return;
                }
                if (MessageBox.Show(this, "有新版 v" + info.Version + " (目前 " + Version + ")。\n\n要現在更新嗎？程式會下載新版、取代舊檔並自動重新開啟。\n已寫入的檔案都已存檔，不會受影響。",
                    AppName + " 更新", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                {
                    SetStatus("已略過更新 v" + info.Version + "，之後可點右下角版本號更新。");
                    return;
                }
                Cursor = Cursors.WaitCursor;
                SetStatus("正在下載 v" + info.Version + "…");
                Application.DoEvents();
                string r = null;
                var th = new System.Threading.Thread(() => r = Updater.Install(info));
                th.Start();
                while (th.IsAlive) { Application.DoEvents(); System.Threading.Thread.Sleep(50); }
                Cursor = Cursors.Default;
                if (r != "")
                {
                    SetStatus("更新失敗：" + r, true);
                    Warn("更新失敗：\n" + r + "\n\n可以手動到以下網址下載新版，直接取代舊檔：\n" + Updater.Page);
                    return;
                }
                Updater.Restart(null);
                Close();
            }
            finally { updating = false; }
        }

        readonly List<string> statusLog = new List<string>();

        /// <summary>回饋：截目前畫面 + 程式狀態，存到共用資料夾</summary>
        void SendFeedback()
        {
            Bitmap shot = null;
            try { shot = new Bitmap(Width, Height); DrawToBitmap(shot, new Rectangle(0, 0, Width, Height)); } catch { shot = null; }
            try { Feedback.Show(this, FeedbackState, shot); }
            finally { if (shot != null) shot.Dispose(); }
        }

        string FeedbackState()
        {
            var sb = new StringBuilder();
            sb.AppendLine("版本：" + Version + "　時間：" + DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss"));
            sb.AppendLine("使用者：" + Environment.UserName + "　電腦：" + Environment.MachineName + "　Windows：" + Environment.OSVersion.Version);
            sb.AppendLine("程式位置：" + Application.ExecutablePath);
            sb.AppendLine("TUMs：" + (tums != null ? Path.GetFileName(tums.Path) + " (" + tums.ToolCode + ")" : "-"));
            sb.AppendLine("Book：" + (book != null ? Path.GetFileName(book.Path) + " (" + Rules.KindName(book.Kind) + ")" : "-"));
            sb.AppendLine("使用率：" + (usage != null ? Path.GetFileName(usage.Path) : "-"));
            sb.AppendLine("頁面：" + (pgForm.Visible ? "點位 / 表單" : pgInfo.Visible ? "更新資訊" : "篩選填寫"));
            sb.AppendLine("篩選：Scada=" + cbScada.Text + "　Tool Location=" + cbLoc.Text + "　VMB Area=" + string.Join("/", areaSel) + "　GAS=" + txtGas.Text + "　柱位=" + txtCol.Text);
            sb.AppendLine("填寫：Tool Code=" + txtTool.Text + "　Chamber=" + txtChamber.Text + "　機台柱位=" + txtMCol.Text + "　VMBStick=" + cbStick.Text + "　管長=" + txtPipe.Text + "　" + lblTpoc.Text);
            sb.AppendLine("最近的狀態列訊息：");
            foreach (var l in statusLog.Skip(Math.Max(0, statusLog.Count - 20))) sb.AppendLine("  " + l);
            return sb.ToString();
        }

        void SetStatus(string s, bool err = false)
        {
            statusLog.Add(DateTime.Now.ToString("HH:mm:ss") + (err ? " [!] " : " ") + s);
            if (statusLog.Count > 100) statusLog.RemoveAt(0);
            status.Text = s;
            status.ForeColor = err ? Theme.Mix(Theme.Rose, Color.White, 0.35) : Theme.Sand;
        }

        void Info(string s) { MessageBox.Show(this, s, AppName, MessageBoxButtons.OK, MessageBoxIcon.Information); }
        void Warn(string s) { MessageBox.Show(this, s, AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        bool Ask(string s, bool warn = false)
        {
            return MessageBox.Show(this, s, AppName, MessageBoxButtons.OKCancel, warn ? MessageBoxIcon.Warning : MessageBoxIcon.Question) == DialogResult.OK;
        }

        readonly Queue<Action> pending = new Queue<Action>();

        void RunBusy(string label, Action work, Action done)
        {
            if (busy) { pending.Enqueue(() => RunBusy(label, work, done)); return; }
            busy = true;
            UseWaitCursor = true;
            SetStatus(label + "…");
            Task.Factory.StartNew(() =>
            {
                Exception err = null;
                try { work(); } catch (Exception ex) { err = ex; }
                BeginInvoke((Action)(() =>
                {
                    busy = false;
                    UseWaitCursor = false;
                    if (err != null)
                    {
                        SetStatus(label + " 失敗", true);
                        if (err is XlsxLockedException) Warn(err.Message);
                        else Warn(label + " 失敗：\n" + err.Message);
                    }
                    else
                    {
                        try { done(); } catch (Exception ex) { Warn(ex.Message); }
                    }
                    if (pending.Count > 0) BeginInvoke(pending.Dequeue());
                }));
            });
        }

        Panel MakeCard(string title, Action browse, Action<string> drop)
        {
            var p = new RoundPanel { Dock = DockStyle.Fill, Fill = CardEmpty, Border = Theme.SandDark, Radius = 14, Margin = new Padding(5), Padding = new Padding(12, 6, 12, 4), Cursor = Cursors.Hand, AllowDrop = true };
            var t = new Label { Text = title, Dock = DockStyle.Top, Height = 22, Font = new Font(Font, FontStyle.Bold), ForeColor = Theme.Brown, BackColor = CardEmpty, TextAlign = ContentAlignment.MiddleLeft };
            var f = new Label { Text = "拖入或點選檔案", Dock = DockStyle.Fill, ForeColor = Theme.Muted, BackColor = CardEmpty, TextAlign = ContentAlignment.TopLeft, AutoEllipsis = true };
            p.Controls.Add(f); p.Controls.Add(t);
            p.Tag = f;
            EventHandler click = (s, e) => browse();
            p.Click += click; t.Click += click; f.Click += click;
            DragEventHandler enter = (s, e) => { e.Effect = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None; };
            DragEventHandler dd = (s, e) =>
            {
                var files = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (files == null || files.Length == 0) return;
                // 一次拖多個檔案 → 每個檔案自動判斷是 TUMs / Book / 使用率
                if (files.Length > 1 || IsTxt(files[0])) DropMany(files); else drop(files[0]);
            };
            foreach (Control c in new Control[] { p, t, f }) { c.AllowDrop = true; c.DragEnter += enter; c.DragDrop += dd; }
            return p;
        }

        void SetCard(Panel p, string path)
        {
            if (p == null) return;
            var f = (Label)p.Tag;
            var rp = (RoundPanel)p;
            rp.SetColors(path == null ? CardEmpty : CardFilled, path == null ? Theme.SandDark : Theme.Tan);
            f.Text = path == null ? "拖入或點選檔案" : "✓ " + Path.GetFileName(path);
            f.ForeColor = path == null ? Theme.Muted : Theme.Brown;
        }

        string Browse(string title)
        {
            using (var d = new OpenFileDialog { Title = title, Filter = "Excel 檔 (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|所有檔案|*.*" })
                return d.ShowDialog(this) == DialogResult.OK ? d.FileName : null;
        }

        void HookDrop(Control root, Action<string[]> handler)
        {
            DragEventHandler enter = (s, e) => { e.Effect = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None; };
            DragEventHandler dd = (s, e) =>
            {
                var files = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (files != null) handler(files);
            };
            Action<Control> rec = null;
            rec = c =>
            {
                if (c.AllowDrop) return; // 卡片自己處理
                if (c is TextBox || c is ComboBox) return;
                c.AllowDrop = true; c.DragEnter += enter; c.DragDrop += dd;
                foreach (Control ch in c.Controls) rec(ch);
            };
            rec(root);
        }

        // ================================================================ 主頁
        void BuildMain()
        {
            var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(8, 2, 8, 6) };
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 84));
            for (int i = 0; i < 5; i++) root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            // 1. 三張卡片
            var cards = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1, Margin = Padding.Empty, BackColor = Theme.Bg };
            cards.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            for (int i = 0; i < 3; i++) cards.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.33f));
            cardTums = MakeCard("TUMs", () => { var p = Browse("選擇 TUMs"); if (p != null) LoadTums(p); }, LoadTums);
            cardBook = MakeCard("Book", () => { var p = Browse("選擇 Book"); if (p != null) LoadBook(p); }, LoadBook);
            cardUsage = MakeCard("使用率", () => { var p = Browse("選擇 使用率"); if (p != null) LoadUsage(p); }, LoadUsage);
            cards.Controls.Add(cardTums, 0, 0); cards.Controls.Add(cardBook, 1, 0); cards.Controls.Add(cardUsage, 2, 0);
            root.Controls.Add(cards, 0, 0);

            // 2. 篩選列
            // 篩選列：一行，框框隨視窗寬度縮放，不換行
            var f1 = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 10, RowCount = 1, Margin = new Padding(0, 4, 0, 0), BackColor = Theme.Bg };
            foreach (var pct in new float[] { 14, 10, 22, 34, 20 })
            {
                f1.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                f1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, pct));
            }
            cbScada = new FlatCombo { DropDownStyle = ComboBoxStyle.DropDownList, Width = 90 };
            cbScada.SelectedIndexChanged += (s, e) => { if (!syncing) { areaSel.Clear(); UpdateAreaButton(); } };
            cbLoc = new FlatCombo { DropDownStyle = ComboBoxStyle.DropDownList, Width = 70 };
            btnArea = new RoundButton { Text = "全部", AutoSize = false, Height = 32, Margin = new Padding(3), Glyph = 0, Dock = DockStyle.Fill };
            btnArea.Click += (s, e) => ShowAreaPicker();
            txtGas = new TextBox { Width = 170 };
            txtCol = new TextBox { Width = 80 };
            txtCol.TextChanged += (s, e) => SyncCol(txtCol, txtMCol);
            txtGas.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; DoFind(true); } };
            txtCol.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; DoFind(true); } };
            var cells = new Control[] { Lbl("VMB Scada Status"), Box(cbScada, 60), Lbl("Tool Location"), Box(cbLoc, 50), Lbl("VMB Area"), btnArea, Lbl("GAS Name"), Box(txtGas, 80), Lbl("柱位"), Box(txtCol, 60) };
            for (int i = 0; i < cells.Length; i++)
            {
                if (i % 2 == 1) { cells[i].Dock = DockStyle.Fill; cells[i].MinimumSize = new Size(40, 32); }
                f1.Controls.Add(cells[i], i, 0);
            }
            root.Controls.Add(f1, 0, 1);

            var f2 = new TableLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, ColumnCount = 3, Margin = Padding.Empty };
            f2.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            f2.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            f2.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var f2l = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = Padding.Empty };
            f2l.Controls.Add(Btn("清除篩選", (s, e) => ClearFilter(), BtnKind.Accent));
            f2l.Controls.Add(Btn("重新讀取資料", (s, e) => ReloadAll()));
            f2l.Controls.Add(new Label { Text = "另固定篩 Supply Status =「空」(空白也算)", AutoSize = true, ForeColor = Theme.Muted, Margin = new Padding(8, 9, 12, 0) });
            btnPrev = Btn("", (s, e) => StepTpoc(-1)); btnNext = Btn("", (s, e) => StepTpoc(1));
            btnPrev.Glyph = -1; btnNext.Glyph = 1;
            lblTpoc = new Label { Text = "PORT：-", AutoSize = true, Margin = new Padding(2, 10, 2, 0), ForeColor = Theme.Slate, Font = new Font(Font, FontStyle.Bold) };
            f2l.Controls.AddRange(new Control[] { btnPrev, lblTpoc, btnNext });
            f2.Controls.Add(f2l, 0, 0);
            btnFind = Btn("篩選並找最近點", (s, e) => DoFind(true), BtnKind.Primary);
            btnFind.Font = new Font(Font, FontStyle.Bold);
            f2.Controls.Add(btnFind, 2, 0);
            root.Controls.Add(f2, 0, 2);

            // 3. 填寫格
            var grid = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 5, Margin = Padding.Empty, BackColor = Theme.Surface };
            for (int i = 0; i < 5; i++) grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 20));
            txtDept = new TextBox(); txtTool = new TextBox { CharacterCasing = CharacterCasing.Upper }; txtChamber = new TextBox(); txtMCol = new TextBox(); txtEqK = new TextBox();
            txtP = new TextBox(); txtF = new TextBox(); txtOdd = new TextBox(); txtVDate = new TextBox { Text = Ops.Today };
            txtVendor = new TextBox { Text = "錸恩帕斯", ReadOnly = true }; txtStatus = new TextBox { Text = "預排" };
            txtMCol.TextChanged += (s, e) => { SyncCol(txtMCol, txtCol); UpdatePipe(); };
            txtOdd.Leave += (s, e) => txtOdd.Text = Rules.NormalizeDate(txtOdd.Text);
            txtVDate.Leave += (s, e) => txtVDate.Text = Rules.NormalizeDate(txtVDate.Text);
            lblToolArea = new Label { AutoSize = true, ForeColor = Theme.Slate, Margin = new Padding(4, 0, 0, 0) };
            txtTool.TextChanged += (s, e) => { UpdateToolArea(); if (txtUTool != null && txtUTool.Text != txtTool.Text) txtUTool.Text = txtTool.Text; };
            txtVDate.TextChanged += (s, e) => { if (txtUDate != null && txtUDate.Text != txtVDate.Text) txtUDate.Text = txtVDate.Text; };
            grid.Controls.Add(Field("DEPT", txtDept), 0, 0);
            grid.Controls.Add(Field("Source /Tool Code", txtTool, lblToolArea), 1, 0);
            grid.Controls.Add(Field("Tool Chamber", txtChamber), 2, 0);
            grid.Controls.Add(Field("機台柱位", txtMCol), 3, 0);
            grid.Controls.Add(Field("EQ(K)", txtEqK), 4, 0);
            grid.Controls.Add(Field("壓力 (kg/cm2)", txtP), 0, 1);
            grid.Controls.Add(Field("流量 (LPM)", txtF), 1, 1);
            grid.Controls.Add(Field("ODD", txtOdd), 2, 1);
            grid.Controls.Add(Field("排點日期", txtVDate), 3, 1);
            var half = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, AutoSize = true, Margin = Padding.Empty, BackColor = Theme.Surface };
            half.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); half.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            half.Controls.Add(Field("廠商", txtVendor), 0, 0); half.Controls.Add(Field("Supply Status", txtStatus), 1, 0);
            grid.Controls.Add(half, 4, 1);
            var tee = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = true, BackColor = Theme.Surface };
            chkTee = new CheckBox { Text = "開 Tee", AutoSize = true, Margin = new Padding(6, 8, 4, 0), ForeColor = Theme.Brown };
            numTee = new NumericUpDown { Minimum = 2, Maximum = 8, Value = 2, Width = 50, Enabled = false };
            teeBoxes = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = Padding.Empty, BackColor = Theme.Surface };
            chkTee.CheckedChanged += (s, e) => UpdateTee();
            numTee.ValueChanged += (s, e) => UpdateTee();
            numTee.Margin = new Padding(3, 6, 3, 3);
            txtPipe = new TextBox { BorderStyle = BorderStyle.None, Dock = DockStyle.Fill, BackColor = Theme.Surface };
            boxPipe = Box(txtPipe, 80);
            lblPipe = new Label { AutoSize = true, Margin = new Padding(2, 10, 16, 0), ForeColor = Theme.Slate, Text = "" };
            tee.Controls.AddRange(new Control[] { Lbl("管長 (M)"), boxPipe, lblPipe, chkTee, Lbl("數量"), numTee, teeBoxes });
            grid.Controls.Add(tee, 0, 2);
            grid.SetColumnSpan(tee, 5);
            var gridCard = new RoundPanel { Dock = DockStyle.Fill, Radius = 14, Padding = new Padding(10, 8, 10, 8), Margin = new Padding(3, 6, 3, 4), Height = 10 };
            gridCard.Controls.Add(grid);
            grid.SizeChanged += (s, e) => gridCard.Height = grid.Height + gridCard.Padding.Vertical;
            gridCard.Height = 170;
            root.Controls.Add(gridCard, 0, 3);

            // 4. VMBStick 列
            var f4 = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = true, Margin = new Padding(0, 4, 0, 0) };
            cbStick = new FlatCombo { Width = 300, DropDownStyle = ComboBoxStyle.DropDown, AutoCompleteMode = AutoCompleteMode.SuggestAppend, AutoCompleteSource = AutoCompleteSource.ListItems };
            cbStick.TextChanged += (s, e) => { MatchGroupToStick(); UpdatePipe(); };
            btnOpen = Btn("打開檔案", (s, e) => OpenBook());
            btnOpen.Visible = false;
            f4.Controls.AddRange(new Control[] {
                Lbl("VMBStick", true), Box(cbStick, 320),
                Btn("寫入", (s, e) => DoWrite(), BtnKind.Primary),
                Btn("清除填寫", (s, e) => DoClear(), BtnKind.Danger),
                Btn("篩選機台碼", (s, e) => ToolFilter()),
                Btn("複製機台碼", (s, e) => { if (txtTool.Text.Trim() != "") { Clipboard.SetText(txtTool.Text.Trim()); SetStatus("已複製機台碼 " + txtTool.Text.Trim()); } }),
                btnOpen });
            root.Controls.Add(f4, 0, 4);

            // 5. 更新點位
            var f5 = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = true, Margin = new Padding(0, 0, 0, 2) };
            txtSrc = new FlatCombo { DropDownStyle = ComboBoxStyle.DropDown, AutoCompleteMode = AutoCompleteMode.SuggestAppend, AutoCompleteSource = AutoCompleteSource.ListItems };
            txtDst = new FlatCombo { DropDownStyle = ComboBoxStyle.DropDown, AutoCompleteMode = AutoCompleteMode.SuggestAppend, AutoCompleteSource = AutoCompleteSource.ListItems };
            lblSrcInfo = new Label { AutoSize = true, ForeColor = Theme.Slate, Margin = new Padding(2, 10, 8, 0) };
            lblDstInfo = new Label { AutoSize = true, ForeColor = Theme.Slate, Margin = new Padding(2, 10, 8, 0) };
            txtSrc.TextChanged += (s, e) => lblSrcInfo.Text = PointInfo(txtSrc.Text);
            txtDst.TextChanged += (s, e) => lblDstInfo.Text = PointInfo(txtDst.Text);
            chkPipe = new CheckBox { Text = "管長重算", Checked = true, AutoSize = true, Margin = new Padding(8, 10, 4, 0), ForeColor = Theme.Brown };
            chkAll = new CheckBox { Text = "全選", AutoSize = true, Visible = false, Margin = new Padding(20, 10, 4, 0), ForeColor = Theme.Brown };
            chkAll.CheckedChanged += (s, e) => { if (toolMode) foreach (ListViewItem it in lv.Items) it.Checked = chkAll.Checked; };
            f5.Controls.AddRange(new Control[] { Lbl("更新點位  來源 (搬出)"), Box(txtSrc, 250), lblSrcInfo, Lbl("目標 (搬入)"), Box(txtDst, 250), lblDstInfo, chkPipe,
                Btn("執行移動", (s, e) => DoMove()), Btn("重新讀取清單", (s, e) => ReloadBook()), chkAll });
            root.Controls.Add(f5, 0, 5);

            // 6. 清單
            lv = new ListView { Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true, GridLines = false, HideSelection = false, MultiSelect = false };
            lv.SelectedIndexChanged += (s, e) => OnListSelect();
            SetGroupColumns();
            root.Controls.Add(ListStyle.Wrap(lv), 0, 6);

            pgMain.Controls.Add(root);
            HookDrop(pgMain, DropMany);
        }

        Control Field(string label, TextBox box, Label extra = null)
        {
            var p = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, AutoSize = true, Margin = new Padding(4, 2, 4, 2), BackColor = Theme.Surface };
            p.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            var head = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = Padding.Empty, BackColor = Theme.Surface };
            head.Controls.Add(new Label { Text = label, AutoSize = true, ForeColor = Theme.Muted, Margin = new Padding(2, 0, 0, 0) });
            if (extra != null) head.Controls.Add(extra);
            var wrap = new RoundInput(box) { Dock = DockStyle.Fill, Margin = new Padding(0, 1, 0, 0) };
            wrap.Fill = Theme.Mix(Theme.Sand, Color.White, 0.7);
            box.BackColor = wrap.Fill;
            if (box.ReadOnly) wrap.SetReadOnlyLook(true);
            p.Controls.Add(head, 0, 0);
            p.Controls.Add(wrap, 0, 1);
            return p;
        }

        void SyncCol(TextBox from, TextBox to)
        {
            if (syncing) return;
            syncing = true;
            if (to.Text != from.Text) to.Text = from.Text;
            syncing = false;
        }

        void UpdateToolArea()
        {
            string t = txtTool.Text.Trim();
            string a = Rules.ToolArea(t);
            lblToolArea.Text = a == "" ? "" : "(" + a + ")";
            lblToolArea.ForeColor = book != null && a != "" && !Rules.ToolMatchesKind(t, book.Kind) ? Theme.Rose : Theme.Slate;
        }

        void UpdateTee()
        {
            numTee.Enabled = chkTee.Checked;
            teeBoxes.Controls.Clear();
            if (chkTee.Checked)
            {
                txtChamber.Text = "V.P";
                txtChamber.ReadOnly = true;
                ((RoundInput)txtChamber.Parent).SetReadOnlyLook(true);
                for (int i = 0; i < (int)numTee.Value; i++)
                {
                    teeBoxes.Controls.Add(new Label { Text = "Tee" + (i + 1) + " Chamber", AutoSize = true, Margin = new Padding(8, 7, 2, 0) });
                    teeBoxes.Controls.Add(Box(new TextBox(), 110));
                }
            }
            else
            {
                txtChamber.ReadOnly = false;
                ((RoundInput)txtChamber.Parent).SetReadOnlyLook(false);
                ((RoundInput)txtChamber.Parent).Fill = Theme.Mix(Theme.Sand, Color.White, 0.7); txtChamber.BackColor = ((RoundInput)txtChamber.Parent).Fill;
                if (txtChamber.Text == "V.P") { var g = CurrentGroup(); txtChamber.Text = g != null && g.Pressure != "" ? g.Chamber : ""; }
            }
        }

        void SetGroupColumns()
        {
            lv.BeginUpdate();
            lv.Items.Clear(); lv.Columns.Clear();
            lv.CheckBoxes = false;
            lv.Columns.Add("[VMB][Submain]Code", 260);
            lv.Columns.Add("Source/Tool Code", 200);
            lv.Columns.Add("差值", 70);
            lv.Columns.Add("剩餘點位", 170);
            lv.Columns.Add("已用", 70);
            lv.Columns.Add("GAS Name", 150);
            lv.Columns.Add("VMB Area", 140);
            lv.Columns.Add("VMB SCADA Status", 120);
            lv.EndUpdate();
            toolMode = false;
            ListStyle.Fit(lv);
            if (chkAll != null) { chkAll.Visible = false; chkAll.Checked = false; }
        }

        void SetToolColumns()
        {
            lv.BeginUpdate();
            lv.Items.Clear(); lv.Columns.Clear();
            lv.CheckBoxes = true;
            lv.Columns.Add("[VMB][Submain]Code-Stick", 290);
            lv.Columns.Add("差值", 70);
            lv.Columns.Add("Tool Chamber", 130);
            lv.Columns.Add("機台柱位", 80);
            lv.Columns.Add("Supply Status", 100);
            lv.Columns.Add("GAS Name", 150);
            lv.Columns.Add("VMB Area", 140);
            lv.Columns.Add("VMB SCADA Status", 120);
            lv.EndUpdate();
            toolMode = true;
            ListStyle.Fit(lv);
            chkAll.Visible = true; chkAll.Checked = false;
        }

        // ---------------------------------------------------------------- 讀檔
        void DropMany(string[] files)
        {
            // 先 TUMs、再 Book、最後 使用率 (Book 讀完會自動重新套用 TUMs 並篩選)
            foreach (var t in files.Where(IsTxt)) LoadRecipients(t);
            var list = files.Where(f => f.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) || f.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase)).ToList();
            Func<string, int> order = f =>
            {
                string n = Path.GetFileName(f).ToUpperInvariant();
                if (n.Contains("使用率")) return 2;
                if (n.Contains("BOOK")) return 1;
                return 0;
            };
            // 拖放事件要先結束，檔案總管才不會卡住，所以延後處理
            BeginInvoke((Action)(() => { foreach (var f in list.OrderBy(order)) DropAny(f); }));
        }

        static bool IsTxt(string f) { return f.EndsWith(".txt", StringComparison.OrdinalIgnoreCase); }

        // Mail 收件者：只用拖進來的 txt，讀一次留在記憶體 (程式不會自己去資料夾找檔案)
        List<string> mailTo, mailCc;
        string mailListName;

        /// <summary>上次拖入的收件者名單，存在這台電腦的使用者資料夾 (不進 exe、不上 GitHub)</summary>
        static string SavedRecipients
        {
            get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), AppName, Mail.RecipientFile); }
        }

        void LoadRecipients(string path)
        {
            try
            {
                var to = Mail.ReadList(path, "收件者");
                var cc = Mail.ReadList(path, "CC");
                if (to.Count == 0 && cc.Count == 0) { Warn(Path.GetFileName(path) + " 裡沒有 [收件者] 或 [CC] 名單。"); return; }
                mailTo = to; mailCc = cc; mailListName = Path.GetFileName(path);
                string saved = "";
                try
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(SavedRecipients));
                    File.Copy(path, SavedRecipients, true);
                    saved = "，已設為預設 (下次開啟自動帶入)";
                }
                catch { saved = "，但無法存成預設"; }
                SetStatus("收件者名單讀入：" + mailListName + " (收件者 " + to.Count + " 位、CC " + cc.Count + " 位)" + saved);
            }
            catch (Exception ex) { Warn("讀取 " + Path.GetFileName(path) + " 失敗：" + ex.Message); }
        }

        /// <summary>開啟時帶入上次拖入的名單</summary>
        void LoadSavedRecipients()
        {
            try
            {
                if (!File.Exists(SavedRecipients)) return;
                var to = Mail.ReadList(SavedRecipients, "收件者");
                var cc = Mail.ReadList(SavedRecipients, "CC");
                if (to.Count == 0 && cc.Count == 0) return;
                mailTo = to; mailCc = cc; mailListName = "預設名單";
                SetStatus("收件者：已帶入預設名單 (收件者 " + to.Count + " 位、CC " + cc.Count + " 位)；要換名單就把新的 " + Mail.RecipientFile + " 拖進來");
            }
            catch { }
        }

        void DropAny(string path)
        {
            string n = Path.GetFileName(path).ToUpperInvariant();
            if (n.Contains("使用率")) { LoadUsage(path); return; }
            if (n.Contains("BOOK")) { LoadBook(path); return; }
            if (current == pgInfo) { LoadSupplied(path); return; }
            // 看分頁判斷
            try
            {
                var r = Xlsx.Reader.Open(path);
                var names = r.Sheets.Select(s => s.Name.Trim().ToUpperInvariant()).ToList();
                if (names.Contains("SG") || names.Contains("COMPONENT") || names.Contains("LDS")) { LoadTums(path); return; }
                if (r.Sheets.Any(s => s.Name.Contains("使用率"))) { LoadUsage(path); return; }
                LoadBook(path);
            }
            catch (Exception ex) { Warn("無法讀取 " + Path.GetFileName(path) + "：\n" + ex.Message + "\n\n(若檔案正在 Excel 開著且是加密/受保護的檔案，請先另存一般 xlsx)"); }
        }

        void LoadBook(string path)
        {
            BookModel b = null;
            RunBusy("讀取 Book " + Path.GetFileName(path), () => { b = BookModel.Load(path); }, () =>
            {
                book = b;
                SetCard(cardBook, path); SetCard(cardBook2, path);
                btnOpen.Visible = true;
                FillFilterCombos();
                FillMoveLists();
                SetStatus("Book 讀入：" + Rules.KindName(book.Kind) + "，" + book.Rows.Count + " 列、" + book.Groups().Count + " 個閥箱 (" + book.SheetName + ")");
                UpdateToolArea();
                if (tums != null) ApplyTums(true);
                if (current == pgForm) Recompare();
            });
        }

        void ReloadBook()
        {
            if (book == null) { SetStatus("請先拖入 Book", true); return; }
            string keep = cbStick.Text;
            BookModel b = null;
            string path = book.Path;
            RunBusy("重新讀取 Book", () => { b = BookModel.Load(path); }, () =>
            {
                b.Original = book.Original;   // 保留第一次拖入時的內容
                book = b;
                FillFilterCombos(true);
                if (toolMode) ToolFilter(); else DoFind(false);
                cbStick.Text = keep;
                FillMoveLists();
                SetStatus("已讀取 " + book.Rows.Count + " 個點位");
            });
        }

        void ReloadAll()
        {
            if (book == null && tums == null && usage == null) { SetStatus("沒有檔案可以重新讀取", true); return; }
            string bp = book != null ? book.Path : null, tp = tums != null ? tums.Path : null, up = usage != null ? usage.Path : null;
            BookModel b = null; TumsInfo t = null; UsageFile u = null;
            RunBusy("重新讀取資料", () =>
            {
                if (bp != null) b = BookModel.Load(bp);
                if (tp != null) t = TumsInfo.Load(tp);
                if (up != null) u = UsageFile.Load(up);
            }, () =>
            {
                if (b != null) { b.Original = book.Original; book = b; FillFilterCombos(true); FillMoveLists(); }
                if (u != null) usage = u;
                if (t != null) { tums = t; ApplyTums(true); }
                else DoFind(false);
                SetStatus("已重新讀取資料");
            });
        }

        void LoadTums(string path)
        {
            TumsInfo t = null;
            RunBusy("讀取 TUMs " + Path.GetFileName(path), () => { t = TumsInfo.Load(path); }, () =>
            {
                tums = t;
                SetCard(cardTums, path);
                ApplyTums(true);
                if (book == null || tums.Col != "")
                    SetStatus("TUMs 讀入：" + tums.ToolCode + "，" + tums.Groups.Count + " 個 PORT" + (tums.Col != "" ? "，柱位 " + tums.Col : "") + (tums.Floor != "" ? "，樓層 " + tums.Floor : ""));
            });
        }

        void LoadUsage(string path)
        {
            UsageFile u = null;
            RunBusy("讀取 使用率 " + Path.GetFileName(path), () => { u = UsageFile.Load(path); }, () =>
            {
                usage = u;
                SetCard(cardUsage, path);
                lblUsageFile.Text = "使用率：" + Path.GetFileName(path);
                SetStatus("使用率讀入：" + usage.Entries.Count + " 列 (" + (usage.LogSheet ?? "沒有變更說明分頁") + ")");
                if (current == pgForm) Recompare();
            });
        }

        void OpenBook()
        {
            if (book == null) return;
            try { Process.Start(new ProcessStartInfo(book.Path) { UseShellExecute = true }); }
            catch (Exception ex) { Warn("無法開啟：" + ex.Message); }
        }

        void FillFilterCombos(bool keep = false)
        {
            string sc = keep ? cbScada.Text : "", lc = keep ? cbLoc.Text : "";
            syncing = true;
            cbScada.Items.Clear(); cbScada.Items.Add("");
            foreach (var s in book.ScadaValues()) cbScada.Items.Add(s);
            cbLoc.Items.Clear(); cbLoc.Items.Add("");
            foreach (var s in book.ToolLocValues()) cbLoc.Items.Add(s);
            cbLoc.Enabled = book.C.ToolLoc > 0;
            cbScada.SelectedItem = cbScada.Items.Contains(sc) ? sc : "";
            cbLoc.SelectedItem = cbLoc.Items.Contains(lc) ? lc : "";
            syncing = false;
            if (!keep) areaSel.Clear();
            UpdateAreaButton();
        }

        // ---------------------------------------------------------------- TUMs 套用
        void ApplyTums(bool refilter)
        {
            if (tums == null) return;
            txtDept.Text = tums.Dept;
            txtTool.Text = tums.ToolCode;
            txtEqK.Text = tums.EqK;
            txtOdd.Text = tums.Odd;
            if (tums.Col != "") txtCol.Text = tums.Col;   // 圖框的柱位 (機台柱位會同步)
            tpocIdx = tums.Groups.Count > 0 ? 0 : -1;
            portDone.Clear();
            ApplyPoint();
            if (book != null && !Rules.ToolMatchesKind(tums.ToolCode, book.Kind))
            {
                // 機台碼跟 Book 區域對不上：不自動選篩選條件、不篩選，跳警告
                syncing = true; cbScada.SelectedItem = ""; cbLoc.SelectedItem = ""; syncing = false;
                areaSel.Clear(); UpdateAreaButton();
                KindMismatch(tums.ToolCode, true);
                return;
            }
            if (book != null)
            {
                var auto = Ops.AutoSelect(book, tums);
                syncing = true;
                cbScada.SelectedItem = cbScada.Items.Contains(auto.Scada) ? auto.Scada : "";
                cbLoc.SelectedItem = cbLoc.Items.Contains(auto.ToolLoc) ? auto.ToolLoc : "";
                syncing = false;
                areaSel.Clear();
                foreach (var x in auto.Areas) areaSel.Add(x);
                UpdateAreaButton();
                string areaNote = auto.Note;
                bool areaWarn = auto.Warn;
                bool kindWarn = !Rules.ToolMatchesKind(tums.ToolCode, book.Kind);
                if (refilter) DoFind(false);
                if (kindWarn) SetStatus("注意：機台 " + tums.ToolCode + " (" + Rules.ToolArea(tums.ToolCode) + ") 不屬於 " + Rules.KindName(book.Kind) + "　" + areaNote, true);
                else SetStatus(status.Text + "　｜　" + areaNote, areaWarn || status.ForeColor != Theme.Sand);
                return;
            }
        }

        TumsGroup CurrentGroup() { return tums != null && tpocIdx >= 0 && tpocIdx < tums.Groups.Count ? tums.Groups[tpocIdx] : null; }
        bool teeAuto;

        /// <summary>帶入目前這組 TPOC：氣體、Tool Chamber (壓力有值才帶)、壓力、流量；A3 區 2~12 個腔體自動開 Tee</summary>
        void ApplyPoint(bool announce = true)
        {
            var g = CurrentGroup();
            if (g == null) { lblTpoc.Text = "PORT：-"; return; }
            lblTpoc.Text = "PORT " + (tpocIdx + 1) + "/" + tums.Groups.Count + "：" + g.Gas + "  " + g.Chamber;
            var bookGases = book != null ? new HashSet<string>(book.Rows.Select(r => r.Gas)) : new HashSet<string>();
            txtGas.Text = Rules.BookGasName(g.Gas, bookGases);
            txtP.Text = g.Pressure;
            txtF.Text = g.Flow;
            bool hasP = g.Pressure.Trim() != "";
            bool a3 = Rules.ToolArea(txtTool.Text.Trim()).StartsWith("A3");
            int n = g.Chambers.Count;
            if (hasP && a3 && n >= 2 && n <= 12)
            {
                teeAuto = true;
                chkTee.Checked = true;
                numTee.Value = Math.Max(numTee.Minimum, Math.Min(numTee.Maximum, n));
                UpdateTee();
                var boxes = teeBoxes.Controls.OfType<RoundInput>().ToList();
                for (int i = 0; i < boxes.Count && i < n; i++) boxes[i].Inner.Text = g.Chambers[i];
            }
            else
            {
                if (teeAuto && chkTee.Checked) { teeAuto = false; chkTee.Checked = false; }
                if (!chkTee.Checked) txtChamber.Text = hasP ? g.Chamber : "";
            }
            if (announce)
                SetStatus("此氣體在圖上有 " + g.CountInGas + " 組，現在是第 " + g.IndexInGas + " 組：" + (g.Chamber == "" ? "(沒有腔體)" : g.Chamber) + " (寫入一次後換下一組)"
                    + (hasP ? "" : "；這組壓力是空白，Tool Chamber 不帶入") + (Rules.NormGas(txtGas.Text) != Rules.NormGas(g.Gas) ? "；圖面 " + g.Gas + " = Book " + txtGas.Text : ""));
        }

        void StepTpoc(int d)
        {
            if (tums == null || tums.Groups.Count == 0) return;
            tpocIdx = Math.Max(0, Math.Min(tums.Groups.Count - 1, tpocIdx + d));
            ApplyPoint();
            DoFind(false);
        }

        /// <summary>VMBStick 文字含某組的 Take_Off_No → 直接用那一組，不輪流</summary>
        void MatchGroupToStick()
        {
            if (tums == null || syncing) return;
            string t = cbStick.Text.Trim();
            if (t == "") return;
            int idx = tums.Groups.FindIndex(g => g.TakeOffNo != "" && t.IndexOf(g.TakeOffNo, StringComparison.OrdinalIgnoreCase) >= 0);
            if (idx >= 0 && idx != tpocIdx) { tpocIdx = idx; ApplyPoint(); }
        }

        // ---------------------------------------------------------------- 篩選
        void UpdateAreaButton()
        {
            btnArea.Text = areaSel.Count == 0 ? "全部" : areaSel.Count == 1 ? areaSel.First() : areaSel.Count + " 個區域";
        }

        void ShowAreaPicker()
        {
            if (book == null) { SetStatus("請先拖入 Book", true); return; }
            var clb = new CheckedListBox { CheckOnClick = true, Width = 260, Height = 280, BorderStyle = BorderStyle.None };
            foreach (var a in book.AreaValues(cbScada.Text)) clb.Items.Add(a, areaSel.Contains(a));
            clb.ItemCheck += (s, e) =>
            {
                string a = (string)clb.Items[e.Index];
                if (e.NewValue == CheckState.Checked) areaSel.Add(a); else areaSel.Remove(a);
                BeginInvoke((Action)UpdateAreaButton);
            };
            var host = new ToolStripControlHost(clb) { Padding = Padding.Empty, Margin = Padding.Empty, AutoSize = false, Size = clb.Size };
            var dd = new ToolStripDropDown { Padding = Padding.Empty };
            dd.Items.Add(host);
            var clr = new ToolStripButton("清除區域選擇");
            clr.Click += (s, e) => { areaSel.Clear(); UpdateAreaButton(); dd.Close(); };
            dd.Items.Add(clr);
            dd.Show(btnArea, new Point(0, btnArea.Height));
        }

        void ClearFilter()
        {
            syncing = true;
            if (cbScada.Items.Count > 0) cbScada.SelectedIndex = 0;
            if (cbLoc.Items.Count > 0) cbLoc.SelectedIndex = 0;
            syncing = false;
            areaSel.Clear(); UpdateAreaButton();
            txtGas.Text = "";
            SetGroupColumns();
            shown.Clear();
            cbStick.Items.Clear(); cbStick.Text = "";
            SetStatus("已清除篩選");
        }

        List<string> GasTokens()
        {
            return txtGas.Text.Split(new[] { ' ', ',', '，', ';', '、' }, StringSplitOptions.RemoveEmptyEntries).ToList();
        }

        string kindWarned = "";

        /// <summary>機台碼與 Book 區域對不上：清空清單、狀態列寫原因；popup = 跳警告視窗 (同一個機台碼自動篩選只跳一次)</summary>
        void KindMismatch(string tool, bool popup)
        {
            string ar = Rules.ToolArea(tool);
            SetGroupColumns(); shown = new List<VmbGroup>();
            SetStatus("機台碼與 Book 區域對不上，沒有篩選：" + tool + " (" + (ar == "" ? "看不出區域" : ar) + ") ≠ " + Rules.KindName(book.Kind), true);
            if (popup || !string.Equals(kindWarned, tool, StringComparison.OrdinalIgnoreCase))
            {
                kindWarned = tool;
                string why = ar == "" ? "機台碼 " + tool + " 看不出區域 (看第 6 碼)" : "機台碼 " + tool + " 是「" + ar + "」(第 6 碼 " + char.ToUpperInvariant(tool.Trim()[5]) + ")";
                Warn(why + "，跟目前的 " + Rules.KindName(book.Kind) + " 對不上，不篩選。\n\n請確認機台碼，或拖入對應區域的 Book。");
            }
        }

        string gcWarned = "";

        /// <summary>WF6：看 GC Code，不看 VMB，沒有規則 → 不篩選，請向總套確認後在 VMBStick 手動輸入</summary>
        void GcManual(bool popup)
        {
            SetGroupColumns(); shown = new List<VmbGroup>();
            cbStick.Items.Clear(); cbStick.Text = "";
            string ex = book.Rows.Where(r => r.IsGc && Rules.GasKey(r.Gas).StartsWith("wf6")).Select(r => r.Code).FirstOrDefault() ?? "FF0833A_10m0";
            SetStatus("WF6 看 GC Code，沒有規則：請向總套確認後，在 VMBStick 手動輸入 GC Code (例如 " + ex + ")，再按「寫入」");
            string key = (tums != null ? tums.ToolCode : "") + "#" + tpocIdx;
            if (popup || gcWarned != key)
            {
                gcWarned = key;
                Info("WF6 要看「GC Code」，不是看 VMB，沒有固定規則，不會自動篩選。\n\n請向總套確認 GC Code，在 VMBStick 手動輸入後按「寫入」：\n  - 只輸入 GC Code (例如 " + ex + ")：寫在 V0\n  - 或輸入 GC Code-點位 (例如 " + ex + "-V0)：寫在指定點位\n\n寫入的位置跟一般點位一樣。");
            }
            cbStick.Focus();
        }

        void DoFind(bool userClick)
        {
            if (book == null) { SetStatus("請先拖入 Book", true); if (userClick) Warn("請先拖入 Book。"); return; }
            string tc = txtTool.Text.Trim();
            if (tc.Length >= 6 && !Rules.ToolMatchesKind(tc, book.Kind)) { KindMismatch(tc, userClick); return; }
            var gtoks = GasTokens();
            if (gtoks.Count > 0 && gtoks.All(t => Rules.GasKey(t).StartsWith("wf6"))) { GcManual(userClick); return; }
            string sc = cbScada.Text, loc = cbLoc.Text;
            var gas = GasTokens();
            var groups = book.Groups().Where(g =>
            {
                var f = g.First;
                if (sc != "" && !string.Equals(f.Scada, sc, StringComparison.OrdinalIgnoreCase)) return false;
                if (areaSel.Count > 0 && !areaSel.Contains(f.Area)) return false;
                if (gas.Count > 0 && !gas.Any(t => Rules.GasMatch(f.Gas, t))) return false;
                if (loc != "" && book.C.ToolLoc > 0 && !g.Rows.Any(r => string.Equals(r.ToolLoc, loc, StringComparison.OrdinalIgnoreCase))) return false;
                return g.Rows.Any(r => r.Available);
            }).ToList();
            var m = Rules.ParseMachine(txtCol.Text);
            bool colOk = m.Valid && m.HasNum;
            foreach (var g in groups) g.Diff = colOk ? Rules.Distance(m, g.Pos) : null;
            // 排序：差值小的優先，再來是閥箱剩下的空點位少的
            groups = groups.OrderBy(g => g.Diff ?? int.MaxValue).ThenBy(g => g.Rows.Count(r => r.Available)).ThenBy(g => g.Code).ToList();
            shown = groups;
            SetGroupColumns();
            lv.BeginUpdate();
            foreach (var g in groups)
            {
                var it = new ListViewItem(g.Code) { UseItemStyleForSubItems = false, Tag = g };
                it.ForeColor = g.First.CodeColor;
                string np = g.NoPlanText;
                var si = it.SubItems.Add(np != "" ? np : "空");
                if (np != "") si.ForeColor = Theme.Rose;
                it.SubItems.Add(g.Diff.HasValue ? "差" + g.Diff.Value : "");
                it.SubItems.Add(g.FreeText);
                it.SubItems.Add(g.Used + "/" + g.Rows.Count);
                it.SubItems.Add(g.First.Gas);
                it.SubItems.Add(g.First.Area);
                it.SubItems.Add(g.First.Scada);
                lv.Items.Add(it);
            }
            lv.EndUpdate();
            ListStyle.Fit(lv);
            if (lv.Items.Count > 0) { lv.Items[0].Selected = true; lv.Items[0].Focused = true; lv.EnsureVisible(0); }
            else { cbStick.Items.Clear(); cbStick.Text = ""; }
            if (!colOk)
            {
                SetStatus("柱位沒有填!  共 " + groups.Count + " 個閥箱 (沒有差值，先依剩餘點位少的排)，請手動填柱位 (例如 6/t、6.5/f、65f0)", true);
                if (userClick) Warn("柱位沒有填!\n請手動填 (例如 6/t、6.5/f、65f0)。");
            }
            else SetStatus("篩選結果 " + groups.Count + " 個閥箱，依差值排序 (柱位 " + m + ")");
        }

        void OnListSelect()
        {
            if (lv.SelectedItems.Count == 0) return;
            var it = lv.SelectedItems[0];
            if (it.Tag is VmbGroup)
            {
                var g = (VmbGroup)it.Tag;
                // 下拉只列空的點位：已經有機台 (或不是「空」) 的點位不能選
                var free = g.Free;
                cbStick.BeginUpdate();
                cbStick.Items.Clear();
                foreach (var r in free) cbStick.Items.Add(r.CodeStick);
                cbStick.EndUpdate();
                cbStick.Text = free.Count > 0 ? free[0].CodeStick : "";
                if (free.Count > 0) txtDst.Text = cbStick.Text;
            }
            else if (it.Tag is BookRow)
            {
                var r = (BookRow)it.Tag;
                cbStick.Text = r.CodeStick;
                txtSrc.Text = r.CodeStick;
            }
        }

        // ---------------------------------------------------------------- 寫入
        /// <summary>管長欄：能自動算就帶入 (使用者改過就不蓋掉)；算不出來 (WF6 的 GC、無法辨識的點位) → 空白，提示手動填</summary>
        void UpdatePipe()
        {
            if (txtPipe == null) return;
            var row = book != null ? book.Find(cbStick.Text) : null;
            int? p = row != null ? Rules.PipeLengthFor(txtMCol.Text.Trim(), row.Code) : null;
            string auto = p.HasValue ? p.Value.ToString() : "";
            string cur = txtPipe.Text.Trim();
            if (cur == "" || cur == pipeAuto) txtPipe.Text = auto;   // 沒手動改過才更新
            pipeAuto = auto;
            if (row == null && cbStick.Text.Trim() == "") { lblPipe.Text = ""; boxPipe.Border = Theme.SandDark; }
            else if (p.HasValue) { lblPipe.Text = txtPipe.Text.Trim() == auto ? "自動計算" : "手動 (自動為 " + auto + ")"; lblPipe.ForeColor = Theme.Slate; boxPipe.Border = Theme.SandDark; }
            else
            {
                lblPipe.Text = row == null ? "無法辨識點位，請手動填" : (txtMCol.Text.Trim() == "" ? "沒有機台柱位，請手動填" : "無法自動計算，請手動填");
                lblPipe.ForeColor = Theme.Rose; boxPipe.Border = Theme.Rose;
            }
            boxPipe.Invalidate();
        }

        BookModel.Fill CollectFill(BookRow target, out string pipeNote)
        {
            var f = new BookModel.Fill
            {
                Dept = txtDept.Text.Trim(), Tool = txtTool.Text.Trim(), Chamber = txtChamber.Text.Trim(), Col = txtMCol.Text.Trim(),
                Pressure = txtP.Text.Trim(), Flow = txtF.Text.Trim(), EqK = txtEqK.Text.Trim(),
                VDate = Rules.NormalizeDate(txtVDate.Text), Vendor = "錸恩帕斯", Odd = Rules.NormalizeDate(txtOdd.Text), Status = txtStatus.Text.Trim()
            };
            var p = Rules.PipeLengthFor(f.Col, target.Code);
            string manual = txtPipe != null ? txtPipe.Text.Trim() : "";
            if (manual != "")
            {
                f.Pipe = manual;
                pipeNote = p.HasValue && p.Value.ToString() == manual ? "" : "管長手動填 " + manual + "M";
            }
            else
            {
                pipeNote = p.HasValue ? "" : "管線長度無法計算，也沒有手動填，不填";
                f.Pipe = p.HasValue ? p.Value.ToString() : "";
            }
            return f;
        }

        /// <summary>點位所在的閥箱標「請勿排點」→ 擋下並警告</summary>
        bool NoPlanBlock(BookRow row)
        {
            var g = book.Groups().FirstOrDefault(x => x.Code == row.Code);
            string np = g == null ? "" : g.NoPlanText;
            if (np == "") return false;
            SetStatus("沒有寫入：" + row.Code + " 是「" + np + "」的閥箱", true);
            Warn("閥箱 " + row.Code + " 標示「" + np + "」，不能寫入。\n\n(S1~S10 有「請勿排點」，空白的點位視為 Book 誤刪)\n請從清單選其他閥箱。");
            return true;
        }

        void DoWrite()
        {
            if (book == null) { Warn("請先拖入 Book。"); return; }
            var row = book.Find(cbStick.Text);
            if (row == null) { Warn("找不到 VMBStick：" + cbStick.Text + "\n請從清單選閥箱，或輸入 Code-Stick (例如 A3VB0935CADP_170f0-S8)。"); return; }
            string teeChamber = null;
            if (chkTee.Checked)
            {
                var boxes = teeBoxes.Controls.OfType<RoundInput>().ToList();
                if (boxes.Any(b => b.Inner.Text.Trim() == "")) { Warn("請填寫每一個 Tee 的 Tool Chamber (共 " + boxes.Count + " 格)。"); return; }
                var tees = boxes.Select(b => b.Inner.Text.Trim()).ToList();
                if (row.Stick.Trim() == "")
                {
                    // 單獨氣源點 (沒有 stick)：要在 Book 插入列，每個 Tee 一列
                    Warn("開 Tee：" + row.Code + " 是單獨氣源點 (沒有 Stick)，需要在 Book 插入列填表，本程式不支援插入列。\n請在 Excel 手動插入列後再填寫。\n\n(選中列的 Tool Chamber 寫「V.P」，其他 Tee 各佔一列：" + string.Join("、", tees) + ")");
                    return;
                }
                // 有 VMB 閥箱 (有 stick)：照一般方式寫在這個點位，不插入列；Tool Chamber 用合併的寫法
                teeChamber = Rules.MergeChambers(tees);
            }
            if (NoPlanBlock(row)) return;
            string pm = txtPipe.Text.Trim(); double pd;
            if (pm != "" && !double.TryParse(pm, out pd)) { Warn("管長請填數字 (單位 M)：" + pm); return; }
            if (pm == "" && !Rules.PipeLengthFor(txtMCol.Text.Trim(), row.Code).HasValue &&
                !Ask("管長無法自動計算 (" + row.CodeStick + ")，管長欄也是空白。\n\n確認不填管長？\n(要填的話按「取消」，在「管長 (M)」欄填入後再寫入)")) return;
            string pipeNote;
            var f = CollectFill(row, out pipeNote);
            if (teeChamber != null) f.Chamber = teeChamber;
            var names = BookModel.FillNames;
            var vals = BookModel.Values(f);
            var blanks = new List<string>();
            for (int i = 0; i < names.Length; i++) if (i != 10 && vals[i].Trim() == "") blanks.Add(names[i]);
            if (blanks.Count > 0 && !Ask("以下欄位是空白：\n  " + string.Join("、", blanks) + "\n\n確認要填入？")) return;
            var cur = book.Current(row);
            var diffs = new List<string>();
            for (int i = 0; i < names.Length; i++)
                if (cur[i].Trim() != "" && cur[i].Trim() != "空" && cur[i].Trim() != vals[i].Trim()) diffs.Add(names[i] + "：" + cur[i] + " → " + (vals[i] == "" ? "(空白)" : vals[i]));
            if (diffs.Count > 0 && !Ask(row.CodeStick + " 目前已有內容：\n\n" + string.Join("\n", diffs) + "\n\n確認要改寫？", true)) return;
            if (!row.EmptyStatus && !Ask("警告：" + row.CodeStick + " 的 Supply Status 是「" + row.Status + "」，不是「空」。\n確定要寫入？", true)) return;
            RunBusy("寫入 " + row.CodeStick, () => Ops.WriteRow(book, row, f), () =>
            {
                txtPipe.Text = ""; pipeAuto = "";   // 手動管長只用一次
                if (chkTee.Checked) { teeAuto = false; chkTee.Checked = false; }   // Tee 只用在這一筆，下一個 PORT 重新判斷
                string msg = "已寫入 " + row.CodeStick + " ← " + f.Tool + " " + f.Chamber + (f.Pipe != "" ? "，管長 " + f.Pipe + "M" : "") + (pipeNote != "" ? "  (" + pipeNote + ")" : "");
                string next = "";
                bool lastPort = false;
                if (tums != null && tpocIdx >= 0)
                {
                    portDone.Add(tpocIdx);
                    lastPort = tpocIdx == tums.Groups.Count - 1;
                    if (tpocIdx < tums.Groups.Count - 1)
                    {
                        var prevGas = CurrentGroup().Gas;
                        tpocIdx++;
                        ApplyPoint(false);
                        var g = CurrentGroup();
                        next = Rules.NormGas(prevGas) == Rules.NormGas(g.Gas)
                            ? "；Tool Chamber 已換成下一個 PORT：" + g.Chamber + " (此氣體第 " + g.IndexInGas + "/" + g.CountInGas + " 組)"
                            : "；" + prevGas + " 全部組都寫完，換下一種氣體：" + g.Gas + " " + g.Chamber;
                    }
                    else next = "；全部氣體都寫完了 ✓";
                }
                FillMoveLists();
                if (toolMode) ToolFilter(); else DoFind(false);
                SetStatus(msg + next);
                if (lastPort)
                {
                    int total = tums.Groups.Count;
                    var miss = Enumerable.Range(0, total).Where(i => !portDone.Contains(i)).ToList();
                    if (miss.Count == 0)
                        Info("已全部填入完成 ✓\n\n" + tums.ToolCode + " 共 " + total + " 個 PORT (" + total + "/" + total + ") 都已寫入 Book。\n下一步：到「點位 / 表單」頁寫入表單、使用率與 Mail。");
                    else
                        Warn("已寫到最後一個 PORT (" + total + "/" + total + ")，但還有 " + miss.Count + " 個 PORT 沒寫入：\n" +
                             string.Join("\n", miss.Select(i => "PORT " + (i + 1) + "：" + tums.Groups[i].Gas + "  " + tums.Groups[i].Chamber)) +
                             "\n\n用 PORT 旁邊的左右鍵切回去補寫。");
                }
            });
        }

        void DoClear()
        {
            if (book == null) { Warn("請先拖入 Book。"); return; }
            var rows = new List<BookRow>();
            if (toolMode)
                foreach (ListViewItem it in lv.CheckedItems) if (it.Tag is BookRow) rows.Add((BookRow)it.Tag);
            if (rows.Count == 0)
            {
                var r = book.Find(cbStick.Text);
                if (r == null) { Warn("找不到 VMBStick：" + cbStick.Text); return; }
                rows.Add(r);
            }
            string list = string.Join("\n", rows.Take(25).Select(r => "  " + r.CodeStick + "  " + r.Tool + "  " + r.Chamber + "  [" + r.Status + "]")) + (rows.Count > 25 ? "\n  … 共 " + rows.Count + " 列" : "");
            if (!Ask("清除以下 " + rows.Count + " 列的填寫內容 (DEPT、Tool Code、Tool Chamber、機台柱位、壓力、流量、EQ(K)、承商排點日期、排點廠商、ODD Date、管線長度)，Supply Status 改回「空」：\n\n" + list + "\n\n直接寫進 Book，無法用 Ctrl+Z 復原。確定？", true)) return;
            RunBusy("清除填寫", () => Ops.ClearRows(book, rows), () =>
            {
                FillMoveLists();
                if (toolMode) ToolFilter(); else DoFind(false);
                SetStatus("已清除 " + rows.Count + " 列");
            });
        }

        void ToolFilter()
        {
            if (book == null) { Warn("請先拖入 Book。"); return; }
            string t = txtTool.Text.Trim();
            if (t == "") { Warn("請先填 Source /Tool Code。"); return; }
            if (!Rules.ToolMatchesKind(t, book.Kind)) { KindMismatch(t, true); return; }
            var rows = book.Rows.Where(r => string.Equals(r.Tool.Trim(), t, StringComparison.OrdinalIgnoreCase)).ToList();
            SetToolColumns();
            lv.BeginUpdate();
            foreach (var r in rows)
            {
                var it = new ListViewItem(r.CodeStick) { UseItemStyleForSubItems = false, Tag = r };
                it.ForeColor = r.CodeColor;
                it.SubItems.Add(DiffText(r));
                it.SubItems.Add(r.Chamber); it.SubItems.Add(r.Col); it.SubItems.Add(r.Status);
                it.SubItems.Add(r.Gas); it.SubItems.Add(r.Area); it.SubItems.Add(r.Scada);
                lv.Items.Add(it);
            }
            lv.EndUpdate();
            SetStatus("機台 " + t + " 在 Book 共 " + rows.Count + " 列");
        }

        /// <summary>機台柱位 (這列的機台柱位，沒有就用篩選列的柱位) 到閥箱的差值</summary>
        string DiffText(BookRow r)
        {
            var m = Rules.ParseMachine(r.Col);
            if (!(m.Valid && m.HasNum)) m = Rules.ParseMachine(txtCol.Text);
            if (!(m.Valid && m.HasNum)) return "";
            var pos = Rules.ParseSource(r.Code);
            int? d = null;
            try { d = Rules.Distance(m, pos); } catch { }
            return d.HasValue ? "差" + d.Value : "";
        }

        string PointInfo(string codeStick)
        {
            if (book == null || codeStick.Trim() == "") return "";
            var r = book.Find(codeStick);
            if (r == null) return "(找不到)";
            return "機台：" + (r.Tool == "" ? "-" : r.Tool) + "  柱位：" + (r.Col == "" ? "-" : r.Col) + "  狀態：" + (r.Status == "" ? "空" : r.Status);
        }

        void FillMoveLists()
        {
            if (book == null) return;
            string s0 = txtSrc.Text, d0 = txtDst.Text;
            var src = book.Rows.Where(r => r.Tool.Trim() != "").Select(r => (object)r.CodeStick).ToArray();
            // 目標 (搬入)：已經有機台碼的點位、VE / V0 / V1 不列出
            var dst = book.Rows.Where(r => !r.BannedTarget && r.Tool.Trim() == "").Select(r => (object)r.CodeStick).Distinct().ToArray();
            txtSrc.BeginUpdate(); txtSrc.Items.Clear(); txtSrc.Items.AddRange(src); txtSrc.EndUpdate();
            txtDst.BeginUpdate(); txtDst.Items.Clear(); txtDst.Items.AddRange(dst); txtDst.EndUpdate();
            txtSrc.Text = s0; txtDst.Text = d0;
            lblSrcInfo.Text = PointInfo(s0); lblDstInfo.Text = PointInfo(d0);
        }

        void DoMove()
        {
            if (book == null) { Warn("請先拖入 Book。"); return; }
            var src = book.Find(txtSrc.Text); var dst = book.Find(txtDst.Text);
            if (src == null || dst == null) { Warn("請從清單選擇(或完整輸入)來源與目標的 VMB Code-VMBStick。"); return; }
            if (src == dst) { Warn("來源和目標是同一個點位。"); return; }
            if (dst.BannedTarget) { Warn("目標的 VMBStick 是 " + dst.Stick + " (V 開頭的 port，例如 V、VE、VE1、V1，不能使用)。"); return; }
            if (dst.Tool.Trim() != "") { Warn("目標 " + dst.CodeStick + " 已經有機台 " + dst.Tool + "，不能搬入。\n請選沒有機台碼的點位。"); return; }
            if (src.Tool.Trim() == "") { Warn("來源 " + src.CodeStick + " 沒有機台碼，沒有東西可以搬。"); return; }
            if (NoPlanBlock(dst)) return;
            // 注意事項
            string note;
            var pipes = Ops.MovePipes(book, src, dst, chkPipe.Checked, out note);
            var f = book.FillOf(src);
            if (book.C.Pipe > 0 && pipes.ContainsKey(book.C.Pipe)) f.Pipe = pipes[book.C.Pipe];
            var warn = new List<string>();
            if (!dst.EmptyStatus) warn.Add("目標的 Supply Status 目前不是「空」(" + dst.Status + ")");
            var names = BookModel.FillNames; var cur = book.Current(dst); var vals = BookModel.Values(f);
            for (int i = 0; i < names.Length; i++)
                if (cur[i].Trim() != "" && cur[i].Trim() != "空" && cur[i].Trim() != vals[i].Trim())
                    warn.Add(names[i] + " 目前已有內容：" + cur[i] + " → 將改為 " + (vals[i] == "" ? "(空白)" : vals[i]));
            if (note != "") warn.Add(note);
            string msg = "要把 [" + src.CodeStick + "] 的資料移到 [" + dst.CodeStick + "] 嗎？\n來源會被清空，Supply Status 改回「空」。";
            if (warn.Count > 0) msg += "\n\n注意：\n  - " + string.Join("\n  - ", warn);
            if (MessageBox.Show(this, msg, AppName, MessageBoxButtons.YesNo, warn.Count > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Question) != DialogResult.Yes) { SetStatus("已取消"); return; }
            string result = null;
            string sName = src.CodeStick, dName = dst.CodeStick;
            RunBusy("執行移動", () => { result = Ops.Move(book, src, dst, chkPipe.Checked); }, () =>
            {
                FillMoveLists();
                if (toolMode) ToolFilter(); else DoFind(false);
                SetStatus("已把 [" + sName + "] 移到 [" + dName + "]。" + (result != "" ? "  " + result : ""), result != "");
            });
        }

        void CheckArea()
        {
            if (book == null) { Warn("請先拖入 Book。"); return; }
            var rows = Ops.AreaMismatch(book);
            if (rows.Count == 0) { Info("VMB Scada Status 與 VMB Area 全部一致。"); return; }
            string list = string.Join("\n", rows.Take(30).Select(r => "  第 " + r.R + " 列  " + r.CodeStick + "：" + r.Area + "  Scada「" + r.Scada + "」→「" + Rules.ScadaFromArea(r.Area) + "」"));
            if (!Ask("有 " + rows.Count + " 列 VMB Scada Status 與 VMB Area 不一致：\n\n" + list + (rows.Count > 30 ? "\n  …" : "") + "\n\n要修正嗎？")) return;
            RunBusy("修正 Area", () => Ops.FixArea(book, rows), () => { SetStatus("已修正 " + rows.Count + " 列 VMB Scada Status"); });
        }

        void CheckRemoved()
        {
            if (book == null) { Warn("請先拖入 Book。"); return; }
            var rows = Ops.RemovedTools(book);
            if (rows.Count == 0) { Info("沒有「機台碼空白但 Supply Status 還是預排」的列。"); return; }
            string list = string.Join("\n", rows.Take(30).Select(r => "  第 " + r.R + " 列  " + r.CodeStick + "  " + r.Chamber + "  " + r.Col));
            if (!Ask("有 " + rows.Count + " 列 Source /Tool Code 是空的，但 Supply Status 還是「預排」(視為機台已移除)：\n\n" + list + (rows.Count > 30 ? "\n  …" : "") + "\n\n清空自動填寫欄位，Supply Status 改回「空」？", true)) return;
            RunBusy("清除已移除機台", () => Ops.ClearRows(book, rows), () => { DoFind(false); SetStatus("已清除 " + rows.Count + " 列已移除機台"); });
        }

        // ================================================================ 點位 / 表單
        void BuildForm()
        {
            var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(8, 2, 8, 6) };
            // 上：點位清單；中：按鈕列；下：使用率表單填入 + Mail；最下：備註
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 290));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 110));

            var top = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, Margin = Padding.Empty };
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40)); top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 60));
            var fu = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, BackColor = Theme.Surface };
            lblUsageFile = new Label { Text = "使用率：(請在主頁拖入使用率檔案)", AutoSize = true, Margin = new Padding(4, 6, 4, 4) };
            lblFormTool = new Label { Text = "機台：-", AutoSize = true, Margin = new Padding(4, 4, 4, 8), Font = new Font(Font, FontStyle.Bold), ForeColor = Theme.Brown };
            fu.Controls.Add(lblUsageFile); fu.Controls.Add(lblFormTool);
            // 使用率表單填入：機台碼、排點日期 (和篩選填寫頁同步) → 寫入使用率 / 輸出使用率圖片
            var inBar = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = Padding.Empty, BackColor = Theme.Surface };
            txtUTool = new TextBox { CharacterCasing = CharacterCasing.Upper };
            txtUDate = new TextBox { Text = txtVDate.Text };
            txtUTool.Text = txtTool.Text;
            txtUTool.TextChanged += (s, e) => { if (txtTool.Text != txtUTool.Text) txtTool.Text = txtUTool.Text; };
            txtUDate.TextChanged += (s, e) => { if (txtVDate.Text != txtUDate.Text) txtVDate.Text = txtUDate.Text; };
            txtUDate.Leave += (s, e) => txtUDate.Text = Rules.NormalizeDate(txtUDate.Text);
            inBar.Controls.AddRange(new Control[] { new Label { Text = "機台碼", AutoSize = true, ForeColor = Theme.Muted, Margin = new Padding(2, 10, 2, 0) }, Box(txtUTool, 130),
                new Label { Text = "排點日期", AutoSize = true, ForeColor = Theme.Muted, Margin = new Padding(8, 10, 2, 0) }, Box(txtUDate, 110) });
            fu.Controls.Add(inBar);
            var imgBar = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = Padding.Empty, BackColor = Theme.Surface };
            imgBar.Controls.Add(Btn("寫入使用率", (s, e) => UsageWrite(), BtnKind.Primary));
            imgBar.Controls.Add(Btn("輸出使用率圖片", (s, e) => ExportUsageImage()));
            imgBar.Controls.Add(Btn("輸出機台點位圖片", (s, e) => ExportToolImage()));
            fu.Controls.Add(imgBar);
            fu.Controls.Add(new Label { Text = "寫入使用率 = 依 Book 加點 / 扣點，變更說明一台機台一列。寫入表單 = 把點位寫進 TUMs 表單的 Take_Off_No。\n圖片另外輸出再自己貼進信件：剪貼簿一次只放一張，請「輸出一張、貼一張」。", AutoSize = true, MaximumSize = new Size(440, 0), ForeColor = Theme.Muted, Margin = new Padding(4, 6, 4, 0) });
            var gU = Section("使用率表單填入", fu);
            txtMail = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Font = new Font(Font.FontFamily, 9f), BorderStyle = BorderStyle.None, BackColor = Theme.Mix(Theme.Sand, Color.White, 0.7), ForeColor = Theme.Brown };
            var kindBar = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, WrapContents = false, BackColor = Theme.Surface };
            kindBar.Controls.Add(new Label { Text = "信件種類", AutoSize = true, ForeColor = Theme.Muted, Margin = new Padding(0, 6, 8, 0) });
            rbPre = new RadioButton { Text = "預排信", Checked = true, AutoSize = true, ForeColor = Theme.Brown, Margin = new Padding(0, 3, 10, 0) };
            rbMod = new RadioButton { Text = "修改信", AutoSize = true, ForeColor = Theme.Brown, Margin = new Padding(0, 3, 10, 0) };
            rbConf = new RadioButton { Text = "確認信", AutoSize = true, ForeColor = Theme.Brown, Margin = new Padding(0, 3, 10, 0) };
            foreach (var rb in new[] { rbPre, rbMod, rbConf }) { rb.CheckedChanged += (s, e) => { if (((RadioButton)s).Checked) BuildMail(); }; kindBar.Controls.Add(rb); }
            var mailBar = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, WrapContents = true, BackColor = Theme.Surface };
            mailBar.Controls.Add(Btn("複製收件者", (s, e) => CopyRecipients("收件者"), BtnKind.Primary));
            mailBar.Controls.Add(Btn("複製 CC", (s, e) => CopyRecipients("CC"), BtnKind.Primary));
            mailBar.Controls.Add(Btn("複製標題", (s, e) => CopyMail(true), BtnKind.Primary));
            mailBar.Controls.Add(Btn("複製內文", (s, e) => CopyMail(false), BtnKind.Primary));
            var mailWrap = new RoundInput(txtMail) { Dock = DockStyle.Fill, Margin = new Padding(0, 4, 0, 0) };
            mailWrap.Fill = txtMail.BackColor;
            var mailBody = new Panel { BackColor = Theme.Surface };
            mailBody.Controls.Add(mailWrap); mailBody.Controls.Add(mailBar); mailBody.Controls.Add(kindBar);
            var gM = Section("Mail", mailBody);
            top.Controls.Add(gU, 0, 0); top.Controls.Add(gM, 1, 0);
            root.Controls.Add(top, 0, 2);

            var mid = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill };
            mid.Controls.Add(Btn("寫入表單", (s, e) => FormWrite(), BtnKind.Primary));
            mid.Controls.Add(Btn("重新比對", (s, e) => Recompare()));
            mid.Controls.Add(Btn("全部清除", (s, e) => { formItems.Clear(); lvForm.Items.Clear(); txtNote1.Text = ""; txtNote2.Text = ""; SetStatus("已清除表單清單"); }, BtnKind.Danger));
            root.Controls.Add(mid, 0, 1);

            lvForm = new ListView { Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true, GridLines = false };
            foreach (var c in new[] { "GAS Name|130", "[VMB][Submain]Code-Stick|250", "VMB Area|120", "使用率 位置|150", "已使用|70", "使用率|200", "TUMs PORT|190", "TUMs|240" })
            {
                var p = c.Split('|'); lvForm.Columns.Add(p[0], int.Parse(p[1]));
            }
            root.Controls.Add(ListStyle.Wrap(lvForm), 0, 0);

            var notes = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, Margin = Padding.Empty };
            notes.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); notes.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            txtNote1 = new TextBox { Multiline = true, BorderStyle = BorderStyle.None, BackColor = Theme.Surface, ForeColor = Theme.Brown };
            txtNote2 = new TextBox { Multiline = true, BorderStyle = BorderStyle.None, BackColor = Theme.Surface, ForeColor = Theme.Brown };
            var g1 = Section("備註 1", txtNote1);
            var g2 = Section("備註 2", txtNote2);
            notes.Controls.Add(g1, 0, 0); notes.Controls.Add(g2, 1, 0);
            root.Controls.Add(notes, 0, 3);
            pgForm.Controls.Add(root);
        }

        void Recompare()
        {
            string tool = txtTool.Text.Trim();
            lblFormTool.Text = "機台：" + (tool == "" ? "-" : tool + "  (" + Rules.ToolArea(tool) + ")");
            lvForm.Items.Clear();
            formItems.Clear();
            usagePlan = null;
            if (book == null || tool == "") { BuildMail(); return; }
            if (usage != null)
            {
                try { usagePlan = UsageOps.Plan(book, usage, tums, tool, txtVDate.Text); }
                catch (Exception ex) { SetStatus("使用率比對失敗：" + ex.Message, true); }
            }
            formItems = Ops.PlanWriteBack(book, tool, usagePlan, tums);
            foreach (var i in formItems)
            {
                var it = new ListViewItem(i.Gas) { UseItemStyleForSubItems = false };
                it.SubItems.Add(i.CodeStick);
                it.SubItems.Add(i.Area);
                it.SubItems.Add(i.Usage != null ? i.Usage.Sheet + " " + Xlsx.ColName(i.Usage.ColUsed) + i.Usage.Row : "");
                it.SubItems.Add(i.Usage != null ? Xlsx.FormatNum(i.Usage.Used) : "");
                var su = it.SubItems.Add(usage == null ? "(沒有使用率檔)" : i.UsageText);
                if (i.UsageText.Contains("+") || i.UsageText.Contains("-") || i.UsageText.Contains("手動") || i.UsageText.Contains("找不到") || i.UsageText.Contains("無法")) su.ForeColor = Theme.Rose;
                it.SubItems.Add(i.Group != null ? i.Group.Chamber + (i.Group.TPOC != "" ? "  " + i.Group.TPOC : "") : "");
                var st = it.SubItems.Add(tums == null ? "(沒有 TUMs)" : i.TumsText);
                if (i.TumsWrite) st.ForeColor = Theme.Rose;
                if (i.Row == null) it.ForeColor = Theme.Muted;
                it.ToolTipText = i.MatchNote;
                lvForm.Items.Add(it);
            }
            ListStyle.Fit(lvForm);
            BuildMail();
            string up = usagePlan == null ? "" : usagePlan.Error != "" ? "；使用率：" + usagePlan.Error
                : usagePlan.HasWork ? "；使用率待寫入 (" + usagePlan.Changes.Count + " 格" + (usagePlan.LogChanged ? "、變更說明" : "") + ")" : "；使用率已是最新";
            SetStatus("比對完成：機台 " + tool + " 在 Book 有 " + formItems.Count(i => i.Row != null) + " 個點位" + up, usagePlan != null && usagePlan.Notes.Count > 0);
        }

        void UsageWrite()
        {
            if (book == null) { Warn("請先拖入 Book。"); return; }
            if (usage == null) { Warn("請先在主頁拖入 使用率 xlsx。"); return; }
            string tool = txtTool.Text.Trim();
            if (tool == "") { Warn("請先填機台碼。"); return; }
            UsagePlan p;
            try { p = UsageOps.Plan(book, usage, tums, tool, txtVDate.Text); }
            catch (Exception ex) { Warn("使用率規劃失敗：" + ex.Message); return; }
            if (p.Error != "") { Warn(p.Error); return; }
            if (!p.HasWork) { Info("使用率已經是最新的，不需要寫入。" + (p.Notes.Count > 0 ? "\n\n注意：\n  - " + string.Join("\n  - ", p.Notes) : "")); return; }
            if (!Ask(UsageOps.Describe(p) + "\n\n會直接覆蓋原檔，確定寫入？", p.Notes.Count > 0 || p.Changes.Any(c => c.Delta < 0))) { SetStatus("已取消"); return; }
            string result = null;
            RunBusy("寫入使用率", () => { result = UsageOps.Apply(usage, tums, p); }, () =>
            {
                Recompare();
                SetStatus(result.Replace("\n", "；"), p.Notes.Count > 0);
                Info(result);
            });
        }

        MailKind CurrentMailKind() { return rbConf.Checked ? MailKind.Confirm : rbMod.Checked ? MailKind.Modify : MailKind.Pre; }

        MailResult MakeMail()
        {
            string area2 = tums != null ? Mail.Area2(tums.Location) : "";
            if (area2 == "" && book != null)
            {
                string t = txtTool.Text.Trim();
                var r = book.Rows.FirstOrDefault(x => string.Equals(x.Tool.Trim(), t, StringComparison.OrdinalIgnoreCase) && Mail.Area2(x.Area) != "");
                if (r != null) area2 = Mail.Area2(r.Area);
            }
            string dept = txtDept.Text.Trim();
            if (dept == "" && tums != null) dept = tums.Dept;
            return Mail.Build(new MailInput
            {
                Kind = CurrentMailKind(),
                BookKind = book != null ? book.Kind : BookKind.Unknown,
                BookPath = book != null ? book.Path : "",
                Dept = dept, Area2 = area2,
                Micap = tums != null ? tums.Micap : "",
                Tool = txtTool.Text.Trim(), Col = txtMCol.Text.Trim(), Bay = tums != null ? tums.BayId : "",
                Odd = Rules.NormalizeDate(txtOdd.Text), VDate = Rules.NormalizeDate(txtVDate.Text)
            });
        }

        void BuildMail()
        {
            if (txtMail == null) return;
            var m = MakeMail();
            txtMail.Text = "標題：" + m.Subject + "\r\n\r\n" + m.Body + (m.Missing.Count > 0 ? "\r\n(缺少：" + string.Join("、", m.Missing) + "，貼上後自行補上)" : "");
        }

        void CopyMail(bool subject)
        {
            var m = MakeMail();
            BuildMail();
            Clipboard.SetText(subject ? m.Subject : m.Body);
            string what = subject ? "標題" : "內文";
            if (m.Missing.Count > 0) SetStatus("已複製" + what + "；缺少：" + string.Join("、", m.Missing) + " (已用【】標示，貼上後自行補上；可先匯入 Book / TUMs 再複製)", true);
            else SetStatus("已複製" + what + "：" + (subject ? m.Subject : CurrentMailKindName()));
        }

        string CurrentMailKindName() { return rbConf.Checked ? "確認信" : rbMod.Checked ? "修改信" : "預排信"; }

        void CopyRecipients(string section)
        {
            if (mailTo == null && mailCc == null)
            {
                Warn("請把「" + Mail.RecipientFile + "」拖進視窗 (可以跟 TUMs / Book / 使用率 一起拖)。\n拖一次之後會記住，下次開啟自動帶入。");
                return;
            }
            var list = section == "CC" ? mailCc : mailTo;
            if (list == null || list.Count == 0) { Warn(mailListName + " 裡的 [" + section + "] 沒有名單。"); return; }
            Clipboard.SetText(string.Join("; ", list));
            SetStatus("已複製" + (section == "CC" ? " CC" : "收件者") + "：" + list.Count + " 位 (" + mailListName + ")");
        }

        void ExportUsageImage()
        {
            if (usage == null) { Warn("請先在主頁拖入 使用率 xlsx。"); return; }
            string tool = txtTool.Text.Trim();
            if (tool == "") { Warn("請先填 Source /Tool Code (機台碼)。"); return; }
            try
            {
                int n;
                using (var bmp = Mail.RenderUsageLog(usage.Path, tool, out n))
                {
                    if (bmp == null) { Warn("使用率檔的變更說明裡沒有機台 " + tool + " 的紀錄。\n(可以先按「寫入表單」寫回使用率)"); return; }
                    string path = Path.Combine(Path.GetDirectoryName(usage.Path), SafeName(tool) + "_使用率.png");
                    bmp.Save(path, ImageFormat.Png);
                    Clipboard.SetImage(bmp);
                    SetStatus("已輸出【使用率圖片】(" + n + " 筆紀錄)：" + path + "；已複製到剪貼簿 → 貼到內文「使用率更新如下」");
                }
            }
            catch (Exception ex) { Warn("輸出使用率圖片失敗：" + ex.Message); }
        }

        void FormWrite()
        {
            if (book == null) { Warn("請先拖入 Book。"); return; }
            string tool = txtTool.Text.Trim();
            if (tool == "") { Warn("請先填 Source /Tool Code。"); return; }
            if (tums == null) { Warn("請先在主頁拖入 TUMs 檔案。"); return; }
            Recompare();
            var tw = formItems.Where(i => i.TumsWrite).ToList();
            if (tw.Count == 0) { Info("TUMs 表單已經是最新的，不需要寫入。"); return; }
            var lines = tw.Select(i => "  " + i.Gas + "  " + i.CodeStick + "：" + i.TumsText + "\n      " + i.MatchNote).ToList();
            if (!Ask("寫入 TUMs 表單的 Take_Off_No (直接改檔案，請先關閉 Excel)：\n\n" + string.Join("\n", lines))) return;
            string result = null;
            var items = formItems;
            RunBusy("寫入表單", () => { result = Ops.ApplyTumsForm(tums, items); }, () =>
            {
                Recompare();
                Info(result);
                SetStatus(result);
            });
        }

        void ExportToolImage()
        {
            if (book == null) { Warn("請先拖入 Book。"); return; }
            string tool = txtTool.Text.Trim();
            if (tool == "") { Warn("請先填 Source /Tool Code。"); return; }
            var rows = book.Rows.Where(r => string.Equals(r.Tool.Trim(), tool, StringComparison.OrdinalIgnoreCase)).ToList();
            if (rows.Count == 0) { Warn("Book 裡沒有機台 " + tool + " 的列。"); return; }
            try
            {
                using (var bmp = Ops.RenderRows(book, rows))
                {
                    string path = Path.Combine(Path.GetDirectoryName(book.Path), SafeName(tool) + "_book.png");
                    bmp.Save(path, ImageFormat.Png);
                    Clipboard.SetImage(bmp);
                    SetStatus("已輸出【機台點位圖片】(" + rows.Count + " 列)：" + path + "；已複製到剪貼簿 → 貼到內文「" + (rbConf.Checked ? "確認" : rbMod.Checked ? "修改" : "預排") + "如下」");
                }
            }
            catch (Exception ex) { Warn("輸出圖片失敗：" + ex.Message); }
        }

        static string SafeName(string s)
        {
            foreach (var c in Path.GetInvalidFileNameChars()) s = s.Replace(c, '_');
            return s;
        }

        // ================================================================ 更新資訊
        void BuildInfo()
        {
            var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(8, 2, 8, 6) };
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 84));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            var cards = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, Margin = Padding.Empty, BackColor = Theme.Bg };
            cards.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            cards.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); cards.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            cardBook2 = MakeCard("Book", () => { var p = Browse("選擇 Book"); if (p != null) LoadBook(p); }, LoadBook);
            cardSup = MakeCard("已供氣機台 xlsx (GD大表)", () => { var p = Browse("選擇 已供氣機台"); if (p != null) LoadSupplied(p); }, LoadSupplied);
            cards.Controls.Add(cardBook2, 0, 0); cards.Controls.Add(cardSup, 1, 0);
            root.Controls.Add(cards, 0, 0);
            root.Controls.Add(new Label { Text = "提醒：寫入時程式會直接改 Book 檔，請先關閉 Book 檔；請關閉已供氣機台檔。比對時只看機台碼第六位符合這本 Book 的機台。", AutoSize = true, ForeColor = Theme.Rose, Margin = new Padding(6, 6, 4, 2) }, 0, 1);
            var bar = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill };
            bar.Controls.Add(Btn("更新已供氣機台", (s, e) => CompareSupplied(false)));
            bar.Controls.Add(Btn("重新載入已供氣.xlsx", (s, e) => { if (supplied != null) LoadSupplied(supplied.Path); else Warn("請先拖入已供氣機台 xlsx。"); }));
            bar.Controls.Add(Btn("篩選供氣機台", (s, e) => { supFiltered = true; ShowSupRows(); }));
            bar.Controls.Add(Btn("預排 → 供氣中", (s, e) => ApplySupplied(), BtnKind.Primary));
            bar.Controls.Add(Btn("清除篩選", (s, e) => { supFiltered = false; ShowSupRows(); }, BtnKind.Accent));
            bar.Controls.Add(Btn("輸出圖片", (s, e) => ExportListImage()));
            root.Controls.Add(bar, 0, 2);
            lvSup = new ListView { Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true, GridLines = false };
            foreach (var c in new[] { "機台碼|130", "機台區域|90", "Book 列數|80", "預排|60", "供氣中|70", "已供氣日期|110", "結果|260" })
            {
                var p = c.Split('|'); lvSup.Columns.Add(p[0], int.Parse(p[1]));
            }
            root.Controls.Add(ListStyle.Wrap(lvSup), 0, 3);
            pgInfo.Controls.Add(root);
            HookDrop(pgInfo, DropMany);
        }

        void LoadSupplied(string path)
        {
            SuppliedList s = null;
            RunBusy("讀取已供氣機台 " + Path.GetFileName(path), () => { s = SuppliedList.Load(path); }, () =>
            {
                supplied = s;
                SetCard(cardSup, path);
                SetStatus("已供氣機台讀入：" + supplied.Tools.Count + " 台");
                CompareSupplied(false);
            });
        }

        void CompareSupplied(bool silent)
        {
            if (book == null) { if (!silent) Warn("請先拖入 Book。"); return; }
            if (supplied == null) { if (!silent) Warn("請先拖入已供氣機台 xlsx。"); return; }
            supRows.Clear();
            var byTool = book.Rows.Where(r => r.Tool.Trim() != "").GroupBy(r => r.Tool.Trim().ToUpperInvariant()).ToDictionary(g => g.Key, g => g.ToList());
            foreach (var kv in supplied.Tools.OrderBy(k => k.Key))
            {
                if (!Rules.ToolMatchesKind(kv.Key, book.Kind)) continue;
                List<BookRow> rows;
                byTool.TryGetValue(kv.Key, out rows);
                int n = rows == null ? 0 : rows.Count;
                int pre = rows == null ? 0 : rows.Count(r => r.Status == "預排");
                int sup = rows == null ? 0 : rows.Count(r => r.Status == "供氣中");
                string res = n == 0 ? "Book 沒有此機台" : pre > 0 ? "可改供氣中 (" + pre + " 列預排)" : "已是供氣中";
                supRows.Add(new[] { kv.Key, Rules.ToolArea(kv.Key), n.ToString(), pre.ToString(), sup.ToString(), kv.Value, res });
            }
            ShowSupRows();
            SetStatus("比對完成：已供氣清單中屬於 " + Rules.KindName(book.Kind) + " 的機台 " + supRows.Count + " 台，可改供氣中 " + supRows.Count(r => r[6].StartsWith("可改")) + " 台");
        }

        void ShowSupRows()
        {
            lvSup.BeginUpdate();
            lvSup.Items.Clear();
            foreach (var r in supRows)
            {
                if (supFiltered && !r[6].StartsWith("可改")) continue;
                var it = new ListViewItem(r);
                if (r[6].StartsWith("可改")) it.ForeColor = Theme.Rose; else if (r[2] == "0") it.ForeColor = Theme.Muted;
                lvSup.Items.Add(it);
            }
            lvSup.EndUpdate();
            ListStyle.Fit(lvSup);
        }

        void ApplySupplied()
        {
            if (book == null || supplied == null) { Warn("請先拖入 Book 與已供氣機台 xlsx。"); return; }
            var map = new Dictionary<BookRow, string>();
            foreach (var r in book.Rows)
            {
                if (r.Status != "預排" || r.Tool.Trim() == "") continue;
                string d;
                string t = r.Tool.Trim().ToUpperInvariant();
                if (!Rules.ToolMatchesKind(t, book.Kind)) continue;
                if (supplied.Tools.TryGetValue(t, out d)) map[r] = d;
            }
            if (map.Count == 0) { Info("沒有需要從「預排」改成「供氣中」的列。"); return; }
            var tools = map.GroupBy(k => k.Key.Tool.Trim().ToUpperInvariant()).Select(g => "  " + g.Key + "：" + g.Count() + " 列，供氣日期 " + (g.First().Value == "" ? "(今天)" : g.First().Value)).ToList();
            if (!Ask("把以下機台的 Supply Status「預排」改成「供氣中」並填入供氣日期：\n\n" + string.Join("\n", tools.Take(40)) + (tools.Count > 40 ? "\n  …" : "") + "\n\n共 " + map.Count + " 列。確定？")) return;
            RunBusy("預排 → 供氣中", () => Ops.SupplyUpdate(book, map), () =>
            {
                CompareSupplied(true);
                SetStatus("已改為供氣中：" + map.Count + " 列");
            });
        }

        void ExportListImage()
        {
            if (book == null) { Warn("請先拖入 Book。"); return; }
            var tools = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (ListViewItem it in lvSup.Items) if (it.SubItems[2].Text != "0") tools.Add(it.SubItems[0].Text);
            if (tools.Count == 0) { Warn("清單裡沒有在 Book 裡的已供氣機台。"); return; }
            var rows = book.Rows.Where(r => tools.Contains(r.Tool.Trim())).ToList();
            try
            {
                using (var bmp = Ops.RenderRows(book, rows))
                {
                    string path = Path.Combine(Path.GetDirectoryName(book.Path), "已供氣_" + DateTime.Today.ToString("yyyyMMdd") + ".png");
                    bmp.Save(path, ImageFormat.Png);
                    Clipboard.SetImage(bmp);
                    SetStatus("已輸出【已供氣圖片】(" + tools.Count + " 台、" + rows.Count + " 列)：" + path + "；已複製到剪貼簿");
                }
            }
            catch (Exception ex) { Warn("輸出圖片失敗：" + ex.Message); }
        }
    }
}
