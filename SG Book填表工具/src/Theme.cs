// SG Book填表工具 - 色卡與圓角元件 (色卡：palette.ase)
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace SGFill
{
    public static class Theme
    {
        // palette.ase
        public static readonly Color Brown = Color.FromArgb(0x35, 0x22, 0x08);   // 深咖啡：文字、標題
        public static readonly Color Slate = Color.FromArgb(0x7E, 0x7F, 0x9A);   // 灰藍：主要按鈕、表頭
        public static readonly Color Sand = Color.FromArgb(0xE4, 0xDF, 0xDA);    // 暖灰：底色、一般按鈕
        public static readonly Color Tan = Color.FromArgb(0xD4, 0xB4, 0x83);     // 駝色：已載入、清除篩選
        public static readonly Color Rose = Color.FromArgb(0xC1, 0x66, 0x6B);    // 玫瑰：警示、清除

        // 由色卡調出的淺色
        public static readonly Color Bg = Mix(Sand, Color.White, 0.55);          // 視窗底
        public static readonly Color Surface = Color.White;                      // 輸入框 / 區塊
        public static readonly Color SandDark = Mix(Sand, Brown, 0.12);          // 邊框
        public static readonly Color TanLight = Mix(Tan, Color.White, 0.55);     // 已載入卡片
        public static readonly Color SlateLight = Mix(Slate, Color.White, 0.78); // 選取列
        public static readonly Color Muted = Mix(Brown, Sand, 0.45);             // 次要文字

        public const int Radius = 10;

        public static Color Mix(Color a, Color b, double t)
        {
            return Color.FromArgb((int)(a.R + (b.R - a.R) * t), (int)(a.G + (b.G - a.G) * t), (int)(a.B + (b.B - a.B) * t));
        }

        public static GraphicsPath Round(RectangleF r, float rad)
        {
            var p = new GraphicsPath();
            float d = Math.Min(rad * 2, Math.Min(r.Width, r.Height));
            if (d <= 1) { p.AddRectangle(r); return p; }
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        /// <summary>統一的箭頭圖示 (dir: 0 下、-1 左、1 右、-2 上)</summary>
        public static void Chevron(Graphics g, Rectangle r, int dir, Color c)
        {
            var old = g.SmoothingMode;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float s = Math.Max(3.5f, Math.Min(r.Width, r.Height) / 6f);
            float cx = r.X + r.Width / 2f, cy = r.Y + r.Height / 2f;
            PointF[] pts;
            if (dir == 0) pts = new[] { new PointF(cx - s, cy - s / 2), new PointF(cx, cy + s / 2), new PointF(cx + s, cy - s / 2) };
            else if (dir == -2) pts = new[] { new PointF(cx - s, cy + s / 2), new PointF(cx, cy - s / 2), new PointF(cx + s, cy + s / 2) };
            else if (dir < 0) pts = new[] { new PointF(cx + s / 2, cy - s), new PointF(cx - s / 2, cy), new PointF(cx + s / 2, cy + s) };
            else pts = new[] { new PointF(cx - s / 2, cy - s), new PointF(cx + s / 2, cy), new PointF(cx - s / 2, cy + s) };
            using (var p = new Pen(c, 2f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round }) g.DrawLines(p, pts);
            g.SmoothingMode = old;
        }

        public static Color ParentBack(Control c)
        {
            var p = c.Parent;
            while (p != null && (p.BackColor == Color.Transparent || p.BackColor.A < 255)) p = p.Parent;
            return p != null ? p.BackColor : Bg;
        }

        public static int Scale(Control c, int v)
        {
            using (var g = c.CreateGraphics()) return (int)Math.Round(v * g.DpiX / 96f);
        }
    }

    /// <summary>圓角區塊</summary>
    public class RoundPanel : Panel
    {
        public int Radius = Theme.Radius;
        public Color Fill = Theme.Surface;
        public Color Border = Theme.SandDark;
        public float BorderWidth = 1f;

        public RoundPanel()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            BackColor = Color.Transparent;
            Padding = new Padding(6);
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            using (var b = new SolidBrush(Theme.ParentBack(this))) e.Graphics.FillRectangle(b, ClientRectangle);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            var r = new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f);
            using (var path = Theme.Round(r, Radius))
            {
                using (var b = new SolidBrush(Fill)) e.Graphics.FillPath(b, path);
                if (BorderWidth > 0) using (var p = new Pen(Border, BorderWidth)) e.Graphics.DrawPath(p, path);
            }
        }

        public void SetColors(Color fill, Color border)
        {
            Fill = fill; Border = border; Invalidate();
            foreach (Control c in Controls) if (c is Label) c.BackColor = fill;
        }
    }

    public enum BtnKind { Normal, Primary, Accent, Danger, Tab }

    /// <summary>圓角按鈕</summary>
    public class RoundButton : Button
    {
        public BtnKind Kind;
        public bool Selected;   // 分頁按鈕用
        public int Glyph = 99;  // 99 = 沒有箭頭；0 下、-1 左、1 右 (和下拉選單同一種箭頭)
        bool hover, down;

        public RoundButton(BtnKind kind = BtnKind.Normal)
        {
            Kind = kind;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.SupportsTransparentBackColor, true);
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            BackColor = Color.Transparent;
            Cursor = Cursors.Hand;
            MinimumSize = new Size(0, 30);
        }

        protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { hover = false; down = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { down = true; Invalidate(); base.OnMouseDown(e); }
        protected override void OnMouseUp(MouseEventArgs e) { down = false; Invalidate(); base.OnMouseUp(e); }

        public override Size GetPreferredSize(Size proposed)
        {
            var s = TextRenderer.MeasureText(Text == "" ? "M" : Text, Font);
            if (Glyph != 99 && Text == "") return new Size(Math.Max(MinimumSize.Height, s.Height + 12) + 4, Math.Max(MinimumSize.Height, s.Height + 12));
            return new Size(s.Width + Padding.Horizontal + 22, Math.Max(MinimumSize.Height, s.Height + 12));
        }

        void Colors(out Color fill, out Color fore, out Color border)
        {
            switch (Kind)
            {
                case BtnKind.Primary: fill = Theme.Slate; fore = Color.White; border = Theme.Slate; break;
                case BtnKind.Accent: fill = Theme.Tan; fore = Theme.Brown; border = Theme.Tan; break;
                case BtnKind.Danger: fill = Color.White; fore = Theme.Rose; border = Theme.Rose; break;
                case BtnKind.Tab:
                    if (Selected) { fill = Theme.Brown; fore = Theme.Sand; border = Theme.Brown; }
                    else { fill = Theme.Sand; fore = Theme.Brown; border = Theme.Sand; }
                    break;
                default: fill = Theme.Sand; fore = Theme.Brown; border = Theme.SandDark; break;
            }
            if (!Enabled) { fill = Theme.Mix(fill, Color.White, 0.5); fore = Theme.Mix(fore, Color.White, 0.5); }
            else if (down) fill = Theme.Mix(fill, Theme.Brown, 0.18);
            else if (hover) fill = Kind == BtnKind.Danger ? Theme.Mix(Theme.Rose, Color.White, 0.85) : Theme.Mix(fill, Color.White, Kind == BtnKind.Primary ? 0.15 : 0.35);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            using (var b = new SolidBrush(Theme.ParentBack(this))) g.FillRectangle(b, ClientRectangle);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Color fill, fore, border;
            Colors(out fill, out fore, out border);
            var r = new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f);
            using (var path = Theme.Round(r, Math.Min(Theme.Radius, Height / 2f)))
            {
                using (var b = new SolidBrush(fill)) g.FillPath(b, path);
                using (var p = new Pen(border, Kind == BtnKind.Danger ? 1.5f : 1f)) g.DrawPath(p, path);
            }
            if (Glyph == 99)
                TextRenderer.DrawText(g, Text, Font, ClientRectangle, fore, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
            else if (Text == "")
                Theme.Chevron(g, ClientRectangle, Glyph, Kind == BtnKind.Normal ? Theme.Slate : fore);
            else
            {
                // 文字 + 右邊的下拉箭頭
                int aw = Height;
                var tr = new Rectangle(8, 0, Width - aw - 8, Height);
                TextRenderer.DrawText(g, Text, Font, tr, fore, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis);
                Theme.Chevron(g, new Rectangle(Width - aw, 0, aw - 4, Height), Glyph, Theme.Slate);
            }
            if (Focused && ShowFocusCues)
                using (var p = new Pen(Theme.Mix(fore, fill, 0.5f)) { DashStyle = DashStyle.Dot })
                using (var fp = Theme.Round(new RectangleF(3.5f, 3.5f, Width - 8f, Height - 8f), Math.Max(2, Theme.Radius - 3)))
                    g.DrawPath(p, fp);
        }
    }

    /// <summary>下拉選單：箭頭與選取色改成色卡樣式 (和按鈕的箭頭一致)</summary>
    public class FlatCombo : ComboBox
    {
        public FlatCombo()
        {
            FlatStyle = FlatStyle.Flat;
            DrawMode = DrawMode.OwnerDrawFixed;
            ItemHeight = 20;
            BackColor = Theme.Surface;
            ForeColor = Theme.Brown;
        }

        protected override void OnDrawItem(DrawItemEventArgs e)
        {
            if (e.Index < 0) { using (var b = new SolidBrush(BackColor)) e.Graphics.FillRectangle(b, e.Bounds); return; }
            bool edit = (e.State & DrawItemState.ComboBoxEdit) != 0;
            bool sel = !edit && (e.State & DrawItemState.Selected) != 0;
            using (var b = new SolidBrush(sel ? Theme.SlateLight : BackColor)) e.Graphics.FillRectangle(b, e.Bounds);
            string t = GetItemText(Items[e.Index]);
            if (t == "" && !edit) t = "(全部)";
            TextRenderer.DrawText(e.Graphics, t, Font, new Rectangle(e.Bounds.X + 4, e.Bounds.Y, e.Bounds.Width - 6, e.Bounds.Height), Theme.Brown, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
        }

        protected override void WndProc(ref Message m)
        {
            base.WndProc(ref m);
            if (m.Msg == 0x000F || m.Msg == 0x0133 || m.Msg == 0x0014) PaintChrome();
        }

        protected override void OnSelectedIndexChanged(EventArgs e) { base.OnSelectedIndexChanged(e); Invalidate(); }
        protected override void OnEnabledChanged(EventArgs e) { base.OnEnabledChanged(e); Invalidate(); }

        void PaintChrome()
        {
            if (!IsHandleCreated || Width < 20) return;
            using (var g = Graphics.FromHwnd(Handle))
            {
                int w = Math.Min(Height, 26);
                var r = new Rectangle(ClientSize.Width - w, 0, w, ClientSize.Height);
                using (var b = new SolidBrush(BackColor)) g.FillRectangle(b, r);
                using (var p = new Pen(BackColor, 2)) g.DrawRectangle(p, 0, 0, ClientSize.Width - 1, ClientSize.Height - 1);
                Theme.Chevron(g, r, 0, Enabled ? Theme.Slate : Theme.SandDark);
            }
        }
    }

    /// <summary>圓角輸入框外框 (裡面放無邊框的 TextBox / ComboBox)</summary>
    public class RoundInput : RoundPanel
    {
        public Control Inner;
        public RoundInput(Control inner, int width = 0)
        {
            Inner = inner;
            Radius = 8;
            Fill = Theme.Surface;
            Border = Theme.SandDark;
            Padding = new Padding(8, 6, 6, 4);
            Margin = new Padding(3, 3, 3, 3);
            Height = 32;
            if (width > 0) Width = width;
            var tb = inner as TextBox;
            if (tb != null) { tb.BorderStyle = BorderStyle.None; tb.BackColor = Theme.Surface; }
            var cb = inner as ComboBox;
            if (cb != null) { cb.FlatStyle = FlatStyle.Flat; cb.BackColor = Theme.Surface; Padding = new Padding(6, 4, 4, 2); }
            inner.ForeColor = Theme.Brown;
            inner.Dock = DockStyle.Fill;
            inner.Margin = Padding.Empty;
            Controls.Add(inner);
            inner.GotFocus += (s, e) => { Border = Theme.Slate; BorderWidth = 1.6f; Invalidate(); };
            inner.LostFocus += (s, e) => { Border = Theme.SandDark; BorderWidth = 1f; Invalidate(); };
            inner.EnabledChanged += (s, e) => { Fill = inner.Enabled ? Theme.Surface : Theme.Bg; Invalidate(); };
        }

        public void SetReadOnlyLook(bool ro)
        {
            Fill = ro ? Theme.Mix(Theme.Sand, Color.White, 0.4) : Theme.Surface;
            Inner.BackColor = Fill;
            Invalidate();
        }
    }

    public static class ListStyle
    {
        static bool fitting;

        /// <summary>欄位滿版：依每欄原本寬度的比例，分配清單目前的可用寬度</summary>
        public static void Fit(ListView lv)
        {
            if (fitting || lv.Columns.Count == 0 || lv.ClientSize.Width <= 50) return;
            fitting = true;
            try
            {
                foreach (ColumnHeader c in lv.Columns) if (!(c.Tag is int)) c.Tag = Math.Max(30, c.Width);
                int total = 0;
                foreach (ColumnHeader c in lv.Columns) total += (int)c.Tag;
                int avail = lv.ClientSize.Width - 2, used = 0;
                lv.BeginUpdate();
                for (int i = 0; i < lv.Columns.Count; i++)
                {
                    var c = lv.Columns[i];
                    int w = i == lv.Columns.Count - 1 ? avail - used : (int)Math.Floor(avail * (double)(int)c.Tag / total);
                    w = Math.Max(30, w);
                    if (c.Width != w) c.Width = w;
                    used += w;
                }
                lv.EndUpdate();
            }
            finally { fitting = false; }
        }

        /// <summary>清單：表頭用色卡灰藍，外面包一層圓角框</summary>
        public static RoundPanel Wrap(ListView lv)
        {
            lv.BorderStyle = BorderStyle.None;
            lv.BackColor = Theme.Surface;
            lv.ForeColor = Theme.Brown;
            lv.OwnerDraw = true;
            lv.DrawColumnHeader += (s, e) =>
            {
                using (var b = new SolidBrush(Theme.Slate)) e.Graphics.FillRectangle(b, e.Bounds);
                using (var pen = new Pen(Theme.Mix(Theme.Slate, Color.White, 0.3f))) e.Graphics.DrawLine(pen, e.Bounds.Right - 1, e.Bounds.Top + 5, e.Bounds.Right - 1, e.Bounds.Bottom - 5);
                var r = new Rectangle(e.Bounds.X + 6, e.Bounds.Y, e.Bounds.Width - 8, e.Bounds.Height);
                TextRenderer.DrawText(e.Graphics, e.Header.Text, new Font(lv.Font, FontStyle.Bold), r, Color.White, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
            };
            lv.DrawItem += (s, e) => { };   // 由 DrawSubItem 畫每一格
            lv.DrawSubItem += (s, e) =>
            {
                // 自己畫：Windows 的 DrawDefault 會忽略各格字色 (Book 紅字)，所以不用它
                var g = e.Graphics;
                bool sel = e.Item.Selected;
                Color back = sel ? Theme.SlateLight : (e.ItemIndex % 2 == 1 ? Theme.Mix(Theme.Sand, Color.White, 0.75) : Theme.Surface);
                using (var b = new SolidBrush(back)) g.FillRectangle(b, e.Bounds);
                Color fore = e.Item.UseItemStyleForSubItems ? e.Item.ForeColor : e.SubItem.ForeColor;
                if (fore.IsEmpty || fore == SystemColors.WindowText || fore == Color.Black) fore = Theme.Brown;
                var r = new Rectangle(e.Bounds.X + 4, e.Bounds.Y, e.Bounds.Width - 6, e.Bounds.Height);
                if (e.ColumnIndex == 0 && lv.CheckBoxes)
                {
                    var cs = CheckBoxRenderer.GetGlyphSize(g, System.Windows.Forms.VisualStyles.CheckBoxState.UncheckedNormal);
                    var pt = new Point(e.Bounds.X + 4, e.Bounds.Y + (e.Bounds.Height - cs.Height) / 2);
                    CheckBoxRenderer.DrawCheckBox(g, pt, e.Item.Checked ? System.Windows.Forms.VisualStyles.CheckBoxState.CheckedNormal : System.Windows.Forms.VisualStyles.CheckBoxState.UncheckedNormal);
                    r = new Rectangle(pt.X + cs.Width + 4, e.Bounds.Y, e.Bounds.Width - cs.Width - 10, e.Bounds.Height);
                }
                var font = e.Item.UseItemStyleForSubItems ? e.Item.Font : (e.SubItem.Font ?? e.Item.Font);
                TextRenderer.DrawText(g, e.SubItem.Text, font, r, fore, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                if (sel && e.ColumnIndex == 0)
                    using (var b = new SolidBrush(Theme.Slate)) g.FillRectangle(b, e.Bounds.X, e.Bounds.Y, 3, e.Bounds.Height);
            };
            // 勾選框在自繪模式下要手動重畫
            lv.ItemChecked += (s, e) => lv.Invalidate(e.Item.Bounds);
            lv.MouseUp += (s, e) => { var it = lv.GetItemAt(e.X, e.Y); if (it != null) lv.Invalidate(it.Bounds); };
            lv.Resize += (s, e) => Fit(lv);
            lv.ClientSizeChanged += (s, e) => Fit(lv);
            var p = new RoundPanel { Dock = DockStyle.Fill, Padding = new Padding(4, 6, 4, 6), Radius = 12, Fill = Theme.Surface };
            lv.Dock = DockStyle.Fill;
            p.Controls.Add(lv);
            return p;
        }
    }
}
