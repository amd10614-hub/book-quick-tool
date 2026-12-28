using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SGFill
{
    /// <summary>回饋：說明 + 程式狀態 (+ 畫面截圖) 存到共用資料夾。不附 Book / TUMs / 使用率 檔案本身。</summary>
    static class Feedback
    {
        public const string Folder = @"S:\9999-暫存區(每月1號全面刪除)\明澤";

        public static void Show(MainForm owner, Func<string> stateText, Bitmap screen)
        {
            using (var dlg = new Form())
            {
                dlg.Text = MainForm.AppName + " 回饋";
                dlg.StartPosition = FormStartPosition.CenterParent;
                dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
                dlg.MinimizeBox = dlg.MaximizeBox = false;
                dlg.ShowInTaskbar = false;
                dlg.ClientSize = new Size(560, 400);
                dlg.BackColor = Theme.Bg;
                dlg.Font = owner.Font;
                if (owner.Icon != null) dlg.Icon = owner.Icon;

                var lbl = new Label
                {
                    Text = "遇到什麼問題或想改什麼？(哪一步、看到什麼、希望怎樣)\n會存到：" + Folder,
                    AutoSize = false, Dock = DockStyle.Top, Height = 58, Padding = new Padding(12, 10, 12, 0), ForeColor = Theme.Brown
                };
                var txt = new TextBox { Multiline = true, ScrollBars = ScrollBars.Vertical, Dock = DockStyle.Fill, AcceptsReturn = true, BorderStyle = BorderStyle.FixedSingle };
                var mid = new Panel { Dock = DockStyle.Fill, Padding = new Padding(12, 6, 12, 6) };
                mid.Controls.Add(txt);
                var chkShot = new CheckBox { Text = "附上目前的畫面截圖", Checked = screen != null, Enabled = screen != null, AutoSize = true, ForeColor = Theme.Brown, Margin = new Padding(12, 10, 12, 0) };
                var ok = new Button { Text = "送出", Width = 90, Height = 30, DialogResult = DialogResult.None };
                var cancel = new Button { Text = "取消", Width = 90, Height = 30, DialogResult = DialogResult.Cancel };
                var bottom = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 46, FlowDirection = FlowDirection.LeftToRight, Padding = new Padding(4, 4, 8, 4) };
                bottom.Controls.Add(chkShot);
                var spacer = new Panel { Width = 150, Height = 1 };
                bottom.Controls.Add(spacer);
                bottom.Controls.Add(ok); bottom.Controls.Add(cancel);
                dlg.Controls.Add(mid); dlg.Controls.Add(bottom); dlg.Controls.Add(lbl);
                dlg.CancelButton = cancel;

                ok.Click += (s, e) =>
                {
                    string note = txt.Text.Trim();
                    if (note == "") { MessageBox.Show(dlg, "請先寫一下問題或建議。", dlg.Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
                    string err;
                    string saved = Save(note, stateText(), chkShot.Checked ? screen : null, out err);
                    if (saved == null)
                    {
                        try { Clipboard.SetText(Compose(note, stateText())); } catch { }
                        MessageBox.Show(dlg, "存不到回饋資料夾：\n" + Folder + "\n\n" + err + "\n\n回饋內容已複製到剪貼簿，可以直接貼給明澤。", dlg.Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    MessageBox.Show(dlg, "已送出回饋，謝謝！\n\n" + saved, dlg.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    dlg.DialogResult = DialogResult.OK;
                };
                dlg.Shown += (s, e) => txt.Focus();
                dlg.ShowDialog(owner);
            }
        }

        static string Compose(string note, string state)
        {
            var sb = new StringBuilder();
            sb.AppendLine("【回饋】");
            sb.AppendLine(note);
            sb.AppendLine();
            sb.AppendLine("【程式狀態】");
            sb.AppendLine(state);
            return sb.ToString();
        }

        /// <summary>寫入 回饋資料夾\SG Book回饋_yyyyMMdd_HHmmss_使用者.txt (+ .png)。成功回傳 txt 路徑</summary>
        static string Save(string note, string state, Bitmap screen, out string err)
        {
            err = "";
            try
            {
                if (!Directory.Exists(Folder)) { err = "資料夾不存在或 S 槽沒有連線。"; return null; }
                string user = Safe(Environment.UserName);
                string baseName = "SG Book回饋_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + "_" + user;
                string txtPath = Path.Combine(Folder, baseName + ".txt");
                File.WriteAllText(txtPath, Compose(note, state), new UTF8Encoding(true));
                if (screen != null) screen.Save(Path.Combine(Folder, baseName + ".png"), ImageFormat.Png);
                return txtPath;
            }
            catch (Exception ex) { err = ex.Message; return null; }
        }

        static string Safe(string s)
        {
            var bad = Path.GetInvalidFileNameChars();
            var r = new string((s ?? "").Where(c => !bad.Contains(c)).ToArray()).Trim();
            return r == "" ? "user" : r;
        }
    }
}
