// 图片处理（一个主标签页，内含三个子页，和 SQL 数据导出一样处理）
// 功能：
//   1. 分切：把一张图片按上下 / 左右切成两张，去背景杂色并提亮文字，不改变分辨率
//   2. 合并：把 2 张以上图片按上下 / 左右拼成一张 A5 大小（300DPI），方便打印
//   3. 底色变白：手机拍的照片底色有阴影、发灰，处理成纯白底，深色文字原样不动
// 注意：分切/合并的逻辑一个字没改，只把原来 MainForm 里的两页抽成了这个类，
//      由多功能工具的主窗体挂到 TabControl 上；v20 起三页并进「图片处理」主标签。

using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace MultiTool
{
    public class ImageToolPages
    {
        // ---------- 分切页控件 ----------
        private TextBox txtSplitSrc;
        private RadioButton rbSplitTB;   // 上下分切
        private RadioButton rbSplitLR;   // 左右分切
        private TextBox txtSplitOut;
        private TextBox txtSplitResult;
        private Label lblSplitStatus;
        private string splitOutDir = "";

        // ---------- 合并页控件 ----------
        private ListBox lstMerge;
        private Button btnMoveUp;
        private Button btnMoveDown;
        private RadioButton rbMergeTB;   // 上下合并
        private RadioButton rbMergeLR;   // 左右合并
        private TextBox txtMergeOut;
        private TextBox txtMergeResult;
        private Label lblMergeStatus;
        private string mergeOutDir = "";

        // ---------- 底色变白页控件 ----------
        private ListBox lstWhiten;
        private TextBox txtWhitenThreshold;
        private TextBox txtWhitenOut;
        private TextBox txtWhitenResult;
        private Label lblWhitenStatus;
        private string whitenOutDir = "";

        // A5 纸张（300DPI）：竖版 1748 x 2480，横版 2480 x 1748
        private const int A5_W = 1748;
        private const int A5_H = 2480;

        // ============================================================
        // 图片处理主标签页：三个子页（分切 / 合并 / 底色变白）
        // ============================================================
        public void BuildImagePage(TabPage page)
        {
            TabControl tabs = new TabControl();
            tabs.Dock = DockStyle.Fill;
            page.Controls.Add(tabs);

            TabPage pgSplit = new TabPage("图片分切");
            TabPage pgMerge = new TabPage("图片合并");
            TabPage pgWhiten = new TabPage("底色变白");
            tabs.TabPages.Add(pgSplit);
            tabs.TabPages.Add(pgMerge);
            tabs.TabPages.Add(pgWhiten);
            BuildSplitPage(pgSplit);
            BuildMergePage(pgMerge);
            BuildWhitenPage(pgWhiten);
        }

        // ============================================================
        // 分切页
        // ============================================================
        public void BuildSplitPage(TabPage page)
        {
            Label lb1 = new Label();
            lb1.Text = "源图片：";
            lb1.Location = new Point(16, 20);
            lb1.Size = new Size(90, 20);
            page.Controls.Add(lb1);

            txtSplitSrc = new TextBox();
            txtSplitSrc.Location = new Point(110, 16);
            txtSplitSrc.Size = new Size(420, 24);
            txtSplitSrc.ReadOnly = true;
            page.Controls.Add(txtSplitSrc);

            Button btnPickSrc = new Button();
            btnPickSrc.Text = "选择图片";
            btnPickSrc.Location = new Point(540, 15);
            btnPickSrc.Size = new Size(110, 26);
            btnPickSrc.Click += BtnPickSplitSrc_Click;
            page.Controls.Add(btnPickSrc);

            Label lb2 = new Label();
            lb2.Text = "分切方向：";
            lb2.Location = new Point(16, 60);
            lb2.Size = new Size(90, 20);
            page.Controls.Add(lb2);

            rbSplitTB = new RadioButton();
            rbSplitTB.Text = "上下分切（分成上、下两张）";
            rbSplitTB.Location = new Point(110, 58);
            rbSplitTB.Size = new Size(210, 22);
            rbSplitTB.Checked = true;
            page.Controls.Add(rbSplitTB);

            rbSplitLR = new RadioButton();
            rbSplitLR.Text = "左右分切（分成左、右两张）";
            rbSplitLR.Location = new Point(330, 58);
            rbSplitLR.Size = new Size(210, 22);
            page.Controls.Add(rbSplitLR);

            Label lb3 = new Label();
            lb3.Text = "输出文件夹：";
            lb3.Location = new Point(16, 100);
            lb3.Size = new Size(90, 20);
            page.Controls.Add(lb3);

            txtSplitOut = new TextBox();
            txtSplitOut.Location = new Point(110, 96);
            txtSplitOut.Size = new Size(420, 24);
            txtSplitOut.ReadOnly = true;
            page.Controls.Add(txtSplitOut);

            Button btnPickOut = new Button();
            btnPickOut.Text = "选择文件夹";
            btnPickOut.Location = new Point(540, 95);
            btnPickOut.Size = new Size(110, 26);
            btnPickOut.Click += BtnPickSplitOut_Click;
            page.Controls.Add(btnPickOut);

            Button btnSplit = new Button();
            btnSplit.Text = "开始分切";
            btnSplit.Location = new Point(110, 136);
            btnSplit.Size = new Size(140, 34);
            btnSplit.Click += BtnSplit_Click;
            page.Controls.Add(btnSplit);

            Label lbHint = new Label();
            lbHint.Text = "去背景杂色并提亮文字，不改变分辨率。";
            lbHint.Location = new Point(270, 145);
            lbHint.Size = new Size(380, 20);
            lbHint.ForeColor = Color.Gray;
            page.Controls.Add(lbHint);

            Label lb4 = new Label();
            lb4.Text = "保存路径：";
            lb4.Location = new Point(16, 196);
            lb4.Size = new Size(90, 20);
            page.Controls.Add(lb4);

            txtSplitResult = new TextBox();
            txtSplitResult.Location = new Point(110, 192);
            txtSplitResult.Size = new Size(540, 48);
            txtSplitResult.Multiline = true;
            txtSplitResult.ReadOnly = true;
            txtSplitResult.ScrollBars = ScrollBars.Vertical;
            page.Controls.Add(txtSplitResult);

            Button btnOpenDir = new Button();
            btnOpenDir.Text = "打开文件夹";
            btnOpenDir.Location = new Point(110, 252);
            btnOpenDir.Size = new Size(140, 30);
            btnOpenDir.Click += BtnOpenSplitDir_Click;
            page.Controls.Add(btnOpenDir);

            lblSplitStatus = new Label();
            lblSplitStatus.Text = "";
            lblSplitStatus.Location = new Point(270, 258);
            lblSplitStatus.Size = new Size(380, 20);
            page.Controls.Add(lblSplitStatus);
        }

        private void BtnPickSplitSrc_Click(object sender, EventArgs e)
        {
            OpenFileDialog dlg = new OpenFileDialog();
            dlg.Title = "选择要分切的图片";
            dlg.Filter = "图片文件|*.jpg;*.jpeg;*.png;*.bmp;*.gif;*.tif;*.tiff|所有文件|*.*";
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                txtSplitSrc.Text = dlg.FileName;
                // 输出文件夹默认填源图片所在文件夹
                if (txtSplitOut.Text.Trim() == "")
                {
                    txtSplitOut.Text = Path.GetDirectoryName(dlg.FileName);
                }
            }
        }

        private void BtnPickSplitOut_Click(object sender, EventArgs e)
        {
            FolderBrowserDialog dlg = new FolderBrowserDialog();
            dlg.Description = "选择分切后图片的保存文件夹";
            if (txtSplitOut.Text.Trim() != "" && Directory.Exists(txtSplitOut.Text.Trim()))
            {
                dlg.SelectedPath = txtSplitOut.Text.Trim();
            }
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                txtSplitOut.Text = dlg.SelectedPath;
            }
        }

        private void BtnSplit_Click(object sender, EventArgs e)
        {
            string srcFile = txtSplitSrc.Text.Trim();
            string outDir = txtSplitOut.Text.Trim();
            if (srcFile == "" || !File.Exists(srcFile))
            {
                MessageBox.Show("请先选择一张源图片。", "提示");
                return;
            }
            if (outDir == "" || !Directory.Exists(outDir))
            {
                MessageBox.Show("请先选择输出文件夹。", "提示");
                return;
            }

            try
            {
                lblSplitStatus.Text = "正在处理…";
                Application.DoEvents();

                string name = Path.GetFileNameWithoutExtension(srcFile);
                Bitmap first = null;
                Bitmap second = null;
                string suf1 = "";
                string suf2 = "";

                using (Bitmap src0 = new Bitmap(srcFile))
                using (Bitmap src = To24bpp(src0))
                {
                    if (rbSplitTB.Checked)
                    {
                        // 上下分切：沿高度正中间横切
                        int h1 = src.Height / 2;
                        first = src.Clone(new Rectangle(0, 0, src.Width, h1), PixelFormat.Format24bppRgb);
                        second = src.Clone(new Rectangle(0, h1, src.Width, src.Height - h1), PixelFormat.Format24bppRgb);
                        suf1 = "_上";
                        suf2 = "_下";
                    }
                    else
                    {
                        // 左右分切：沿宽度正中间竖切
                        int w1 = src.Width / 2;
                        first = src.Clone(new Rectangle(0, 0, w1, src.Height), PixelFormat.Format24bppRgb);
                        second = src.Clone(new Rectangle(w1, 0, src.Width - w1, src.Height), PixelFormat.Format24bppRgb);
                        suf1 = "_左";
                        suf2 = "_右";
                    }
                }

                string path1 = Path.Combine(outDir, name + suf1 + ".jpg");
                string path2 = Path.Combine(outDir, name + suf2 + ".jpg");
                try
                {
                    using (Bitmap a = EnhanceText(first))
                    using (Bitmap b = EnhanceText(second))
                    {
                        SaveJpeg(a, path1, 92);
                        SaveJpeg(b, path2, 92);
                    }
                }
                finally
                {
                    if (first != null) first.Dispose();
                    if (second != null) second.Dispose();
                }

                splitOutDir = outDir;
                txtSplitResult.Text = path1 + "\r\n" + path2;
                lblSplitStatus.Text = "完成：已保存 2 张，分辨率与原图一致。";
            }
            catch (Exception ex)
            {
                lblSplitStatus.Text = "处理失败。";
                MessageBox.Show("处理失败：" + ex.Message, "出错", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnOpenSplitDir_Click(object sender, EventArgs e)
        {
            if (splitOutDir != "" && Directory.Exists(splitOutDir))
            {
                Process.Start(splitOutDir);
            }
            else
            {
                MessageBox.Show("还没有处理结果，先点“开始分切”。", "提示");
            }
        }

        // ============================================================
        // 合并页
        // ============================================================
        public void BuildMergePage(TabPage page)
        {
            Label lb1 = new Label();
            lb1.Text = "待合并图片：";
            lb1.Location = new Point(16, 20);
            lb1.Size = new Size(90, 20);
            page.Controls.Add(lb1);

            lstMerge = new ListBox();
            lstMerge.Location = new Point(110, 16);
            lstMerge.Size = new Size(420, 112);
            lstMerge.SelectedIndexChanged += LstMerge_SelectedIndexChanged;
            page.Controls.Add(lstMerge);

            Button btnAdd = new Button();
            btnAdd.Text = "添加图片";
            btnAdd.Location = new Point(540, 16);
            btnAdd.Size = new Size(110, 26);
            btnAdd.Click += BtnAddMerge_Click;
            page.Controls.Add(btnAdd);

            Button btnRemove = new Button();
            btnRemove.Text = "移除选中";
            btnRemove.Location = new Point(540, 52);
            btnRemove.Size = new Size(110, 26);
            btnRemove.Click += BtnRemoveMerge_Click;
            page.Controls.Add(btnRemove);

            Button btnClear = new Button();
            btnClear.Text = "清空";
            btnClear.Location = new Point(540, 88);
            btnClear.Size = new Size(110, 26);
            btnClear.Click += BtnClearMerge_Click;
            page.Controls.Add(btnClear);

            // 上移 / 下移：调整列表顺序，列表顺序就是合并后的顺序
            btnMoveUp = new Button();
            btnMoveUp.Text = "上移";
            btnMoveUp.Location = new Point(110, 136);
            btnMoveUp.Size = new Size(100, 26);
            btnMoveUp.Click += BtnMoveUp_Click;
            page.Controls.Add(btnMoveUp);

            btnMoveDown = new Button();
            btnMoveDown.Text = "下移";
            btnMoveDown.Location = new Point(220, 136);
            btnMoveDown.Size = new Size(100, 26);
            btnMoveDown.Click += BtnMoveDown_Click;
            page.Controls.Add(btnMoveDown);

            Label lbOrder = new Label();
            lbOrder.Text = "列表顺序就是合并后的顺序（上到下 / 左到右）。";
            lbOrder.Location = new Point(330, 142);
            lbOrder.Size = new Size(320, 20);
            lbOrder.ForeColor = Color.Gray;
            page.Controls.Add(lbOrder);

            Label lb2 = new Label();
            lb2.Text = "合并方向：";
            lb2.Location = new Point(16, 180);
            lb2.Size = new Size(90, 20);
            page.Controls.Add(lb2);

            rbMergeTB = new RadioButton();
            rbMergeTB.Text = "上下合并（A5 竖版）";
            rbMergeTB.Location = new Point(110, 178);
            rbMergeTB.Size = new Size(180, 22);
            rbMergeTB.Checked = true;
            page.Controls.Add(rbMergeTB);

            rbMergeLR = new RadioButton();
            rbMergeLR.Text = "左右合并（A5 横版）";
            rbMergeLR.Location = new Point(300, 178);
            rbMergeLR.Size = new Size(180, 22);
            page.Controls.Add(rbMergeLR);

            Label lb3 = new Label();
            lb3.Text = "输出文件夹：";
            lb3.Location = new Point(16, 220);
            lb3.Size = new Size(90, 20);
            page.Controls.Add(lb3);

            txtMergeOut = new TextBox();
            txtMergeOut.Location = new Point(110, 216);
            txtMergeOut.Size = new Size(420, 24);
            txtMergeOut.ReadOnly = true;
            page.Controls.Add(txtMergeOut);

            Button btnPickOut = new Button();
            btnPickOut.Text = "选择文件夹";
            btnPickOut.Location = new Point(540, 215);
            btnPickOut.Size = new Size(110, 26);
            btnPickOut.Click += BtnPickMergeOut_Click;
            page.Controls.Add(btnPickOut);

            Button btnMerge = new Button();
            btnMerge.Text = "开始合并";
            btnMerge.Location = new Point(110, 256);
            btnMerge.Size = new Size(140, 34);
            btnMerge.Click += BtnMerge_Click;
            page.Controls.Add(btnMerge);

            Label lbHint = new Label();
            lbHint.Text = "输出 A5 大小（300DPI），方便打印。";
            lbHint.Location = new Point(270, 265);
            lbHint.Size = new Size(380, 20);
            lbHint.ForeColor = Color.Gray;
            page.Controls.Add(lbHint);

            Label lb4 = new Label();
            lb4.Text = "保存路径：";
            lb4.Location = new Point(16, 312);
            lb4.Size = new Size(90, 20);
            page.Controls.Add(lb4);

            txtMergeResult = new TextBox();
            txtMergeResult.Location = new Point(110, 308);
            txtMergeResult.Size = new Size(540, 24);
            txtMergeResult.ReadOnly = true;
            page.Controls.Add(txtMergeResult);

            Button btnOpenDir = new Button();
            btnOpenDir.Text = "打开文件夹";
            btnOpenDir.Location = new Point(110, 344);
            btnOpenDir.Size = new Size(140, 30);
            btnOpenDir.Click += BtnOpenMergeDir_Click;
            page.Controls.Add(btnOpenDir);

            lblMergeStatus = new Label();
            lblMergeStatus.Text = "";
            lblMergeStatus.Location = new Point(270, 350);
            lblMergeStatus.Size = new Size(380, 20);
            page.Controls.Add(lblMergeStatus);
        }

        private void BtnAddMerge_Click(object sender, EventArgs e)
        {
            OpenFileDialog dlg = new OpenFileDialog();
            dlg.Title = "选择要合并的图片（至少 2 张，可多选）";
            dlg.Filter = "图片文件|*.jpg;*.jpeg;*.png;*.bmp;*.gif;*.tif;*.tiff|所有文件|*.*";
            dlg.Multiselect = true;
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                foreach (string f in dlg.FileNames)
                {
                    if (!lstMerge.Items.Contains(f))
                    {
                        lstMerge.Items.Add(f);
                    }
                }
                // 输出文件夹默认填第一张图所在文件夹
                if (txtMergeOut.Text.Trim() == "" && lstMerge.Items.Count > 0)
                {
                    txtMergeOut.Text = Path.GetDirectoryName(lstMerge.Items[0].ToString());
                }
                UpdateMoveButtons();
            }
        }

        private void BtnRemoveMerge_Click(object sender, EventArgs e)
        {
            if (lstMerge.SelectedIndex >= 0)
            {
                lstMerge.Items.RemoveAt(lstMerge.SelectedIndex);
            }
            UpdateMoveButtons();
        }

        private void BtnClearMerge_Click(object sender, EventArgs e)
        {
            lstMerge.Items.Clear();
            UpdateMoveButtons();
        }

        private void LstMerge_SelectedIndexChanged(object sender, EventArgs e)
        {
            UpdateMoveButtons();
        }

        // 根据选中位置决定上移/下移能不能点
        private void UpdateMoveButtons()
        {
            int idx = lstMerge.SelectedIndex;
            btnMoveUp.Enabled = idx > 0;
            btnMoveDown.Enabled = idx >= 0 && idx < lstMerge.Items.Count - 1;
        }

        private void BtnMoveUp_Click(object sender, EventArgs e)
        {
            int idx = lstMerge.SelectedIndex;
            if (idx > 0)
            {
                object item = lstMerge.Items[idx];
                lstMerge.Items.RemoveAt(idx);
                lstMerge.Items.Insert(idx - 1, item);
                lstMerge.SelectedIndex = idx - 1;
            }
        }

        private void BtnMoveDown_Click(object sender, EventArgs e)
        {
            int idx = lstMerge.SelectedIndex;
            if (idx >= 0 && idx < lstMerge.Items.Count - 1)
            {
                object item = lstMerge.Items[idx];
                lstMerge.Items.RemoveAt(idx);
                lstMerge.Items.Insert(idx + 1, item);
                lstMerge.SelectedIndex = idx + 1;
            }
        }

        private void BtnPickMergeOut_Click(object sender, EventArgs e)
        {
            FolderBrowserDialog dlg = new FolderBrowserDialog();
            dlg.Description = "选择合并后图片的保存文件夹";
            if (txtMergeOut.Text.Trim() != "" && Directory.Exists(txtMergeOut.Text.Trim()))
            {
                dlg.SelectedPath = txtMergeOut.Text.Trim();
            }
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                txtMergeOut.Text = dlg.SelectedPath;
            }
        }

        private void BtnMerge_Click(object sender, EventArgs e)
        {
            if (lstMerge.Items.Count < 2)
            {
                MessageBox.Show("请至少选择 2 张图片。", "提示");
                return;
            }
            string outDir = txtMergeOut.Text.Trim();
            if (outDir == "" || !Directory.Exists(outDir))
            {
                MessageBox.Show("请先选择输出文件夹。", "提示");
                return;
            }

            try
            {
                lblMergeStatus.Text = "正在处理…";
                Application.DoEvents();

                int n = lstMerge.Items.Count;
                int W;
                int H;
                if (rbMergeTB.Checked)
                {
                    // 上下合并：A5 竖版
                    W = A5_W;
                    H = A5_H;
                }
                else
                {
                    // 左右合并：A5 横版
                    W = A5_H;
                    H = A5_W;
                }

                string fileName = "合并图_A5_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".jpg";
                string path = Path.Combine(outDir, fileName);

                using (Bitmap canvas = new Bitmap(W, H, PixelFormat.Format24bppRgb))
                {
                    canvas.SetResolution(300, 300);
                    using (Graphics g = Graphics.FromImage(canvas))
                    {
                        g.Clear(Color.White);
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.SmoothingMode = SmoothingMode.HighQuality;
                        for (int i = 0; i < n; i++)
                        {
                            Rectangle cell;
                            if (rbMergeTB.Checked)
                            {
                                cell = new Rectangle(0, H * i / n, W, H / n);
                            }
                            else
                            {
                                cell = new Rectangle(W * i / n, 0, W / n, H);
                            }
                            using (Bitmap img0 = new Bitmap(lstMerge.Items[i].ToString()))
                            using (Bitmap img = To24bpp(img0))
                            {
                                g.DrawImage(img, FitRect(cell, img.Width, img.Height));
                            }
                        }
                    }
                    SaveJpeg(canvas, path, 92);
                }

                mergeOutDir = outDir;
                txtMergeResult.Text = path;
                lblMergeStatus.Text = "完成：已合并 " + n + " 张，A5 大小（300DPI）。";
            }
            catch (Exception ex)
            {
                lblMergeStatus.Text = "处理失败。";
                MessageBox.Show("处理失败：" + ex.Message, "出错", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnOpenMergeDir_Click(object sender, EventArgs e)
        {
            if (mergeOutDir != "" && Directory.Exists(mergeOutDir))
            {
                Process.Start(mergeOutDir);
            }
            else
            {
                MessageBox.Show("还没有处理结果，先点“开始合并”。", "提示");
            }
        }

        // ============================================================
        // 底色变白页
        // ============================================================
        public void BuildWhitenPage(TabPage page)
        {
            Label lb1 = new Label();
            lb1.Text = "待处理图片：";
            lb1.Location = new Point(16, 20);
            lb1.Size = new Size(90, 20);
            page.Controls.Add(lb1);

            lstWhiten = new ListBox();
            lstWhiten.Location = new Point(110, 16);
            lstWhiten.Size = new Size(420, 112);
            page.Controls.Add(lstWhiten);

            Button btnAdd = new Button();
            btnAdd.Text = "添加图片";
            btnAdd.Location = new Point(540, 16);
            btnAdd.Size = new Size(110, 26);
            btnAdd.Click += BtnAddWhiten_Click;
            page.Controls.Add(btnAdd);

            Button btnRemove = new Button();
            btnRemove.Text = "移除选中";
            btnRemove.Location = new Point(540, 52);
            btnRemove.Size = new Size(110, 26);
            btnRemove.Click += BtnRemoveWhiten_Click;
            page.Controls.Add(btnRemove);

            Button btnClear = new Button();
            btnClear.Text = "清空";
            btnClear.Location = new Point(540, 88);
            btnClear.Size = new Size(110, 26);
            btnClear.Click += BtnClearWhiten_Click;
            page.Controls.Add(btnClear);

            Label lb2 = new Label();
            lb2.Text = "白化阈值：";
            lb2.Location = new Point(16, 146);
            lb2.Size = new Size(90, 20);
            page.Controls.Add(lb2);

            txtWhitenThreshold = new TextBox();
            txtWhitenThreshold.Location = new Point(110, 142);
            txtWhitenThreshold.Size = new Size(60, 24);
            txtWhitenThreshold.Text = "190";
            page.Controls.Add(txtWhitenThreshold);

            Label lbHint = new Label();
            lbHint.Text = "亮度高于这个值变纯白，低于的文字原样不动。数值越小底越白，太小会把浅色字也洗白；默认 190。";
            lbHint.Location = new Point(180, 146);
            lbHint.Size = new Size(470, 20);
            lbHint.ForeColor = Color.Gray;
            page.Controls.Add(lbHint);

            Label lb3 = new Label();
            lb3.Text = "输出文件夹：";
            lb3.Location = new Point(16, 182);
            lb3.Size = new Size(90, 20);
            page.Controls.Add(lb3);

            txtWhitenOut = new TextBox();
            txtWhitenOut.Location = new Point(110, 178);
            txtWhitenOut.Size = new Size(420, 24);
            txtWhitenOut.ReadOnly = true;
            page.Controls.Add(txtWhitenOut);

            Button btnPickOut = new Button();
            btnPickOut.Text = "选择文件夹";
            btnPickOut.Location = new Point(540, 177);
            btnPickOut.Size = new Size(110, 26);
            btnPickOut.Click += BtnPickWhitenOut_Click;
            page.Controls.Add(btnPickOut);

            Button btnWhiten = new Button();
            btnWhiten.Text = "开始处理";
            btnWhiten.Location = new Point(110, 218);
            btnWhiten.Size = new Size(140, 34);
            btnWhiten.Click += BtnWhiten_Click;
            page.Controls.Add(btnWhiten);

            Label lbHint2 = new Label();
            lbHint2.Text = "只动亮色底色（纸面阴影、灰底），深色文字不动；输出文件名加 _白底。";
            lbHint2.Location = new Point(270, 227);
            lbHint2.Size = new Size(380, 20);
            lbHint2.ForeColor = Color.Gray;
            page.Controls.Add(lbHint2);

            Label lb4 = new Label();
            lb4.Text = "保存路径：";
            lb4.Location = new Point(16, 268);
            lb4.Size = new Size(90, 20);
            page.Controls.Add(lb4);

            txtWhitenResult = new TextBox();
            txtWhitenResult.Location = new Point(110, 264);
            txtWhitenResult.Size = new Size(540, 48);
            txtWhitenResult.Multiline = true;
            txtWhitenResult.ReadOnly = true;
            txtWhitenResult.ScrollBars = ScrollBars.Vertical;
            page.Controls.Add(txtWhitenResult);

            Button btnOpenDir = new Button();
            btnOpenDir.Text = "打开文件夹";
            btnOpenDir.Location = new Point(110, 324);
            btnOpenDir.Size = new Size(140, 30);
            btnOpenDir.Click += BtnOpenWhitenDir_Click;
            page.Controls.Add(btnOpenDir);

            lblWhitenStatus = new Label();
            lblWhitenStatus.Text = "";
            lblWhitenStatus.Location = new Point(270, 330);
            lblWhitenStatus.Size = new Size(380, 20);
            page.Controls.Add(lblWhitenStatus);
        }

        private void BtnAddWhiten_Click(object sender, EventArgs e)
        {
            OpenFileDialog dlg = new OpenFileDialog();
            dlg.Title = "选择要处理底色的图片（可多选）";
            dlg.Filter = "图片文件|*.jpg;*.jpeg;*.png;*.bmp;*.gif;*.tif;*.tiff|所有文件|*.*";
            dlg.Multiselect = true;
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                foreach (string f in dlg.FileNames)
                {
                    if (!lstWhiten.Items.Contains(f))
                    {
                        lstWhiten.Items.Add(f);
                    }
                }
                // 输出文件夹默认填第一张图所在文件夹
                if (txtWhitenOut.Text.Trim() == "" && lstWhiten.Items.Count > 0)
                {
                    txtWhitenOut.Text = Path.GetDirectoryName(lstWhiten.Items[0].ToString());
                }
            }
        }

        private void BtnRemoveWhiten_Click(object sender, EventArgs e)
        {
            if (lstWhiten.SelectedIndex >= 0)
            {
                lstWhiten.Items.RemoveAt(lstWhiten.SelectedIndex);
            }
        }

        private void BtnClearWhiten_Click(object sender, EventArgs e)
        {
            lstWhiten.Items.Clear();
        }

        private void BtnPickWhitenOut_Click(object sender, EventArgs e)
        {
            FolderBrowserDialog dlg = new FolderBrowserDialog();
            dlg.Description = "选择处理后图片的保存文件夹";
            if (txtWhitenOut.Text.Trim() != "" && Directory.Exists(txtWhitenOut.Text.Trim()))
            {
                dlg.SelectedPath = txtWhitenOut.Text.Trim();
            }
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                txtWhitenOut.Text = dlg.SelectedPath;
            }
        }

        private void BtnWhiten_Click(object sender, EventArgs e)
        {
            if (lstWhiten.Items.Count < 1)
            {
                MessageBox.Show("请先添加至少 1 张图片。", "提示");
                return;
            }
            string outDir = txtWhitenOut.Text.Trim();
            if (outDir == "" || !Directory.Exists(outDir))
            {
                MessageBox.Show("请先选择输出文件夹。", "提示");
                return;
            }
            int threshold = 190;
            if (!int.TryParse(txtWhitenThreshold.Text.Trim(), out threshold)
                || threshold < 0 || threshold > 255)
            {
                MessageBox.Show("白化阈值请填 0 到 255 之间的整数。", "提示");
                return;
            }

            try
            {
                lblWhitenStatus.Text = "正在处理…";
                Application.DoEvents();

                int n = lstWhiten.Items.Count;
                int done = 0;
                System.Text.StringBuilder sb = new System.Text.StringBuilder();
                foreach (string f in lstWhiten.Items)
                {
                    string name = Path.GetFileNameWithoutExtension(f);
                    string path = Path.Combine(outDir, name + "_白底.jpg");
                    using (Bitmap img0 = new Bitmap(f))
                    using (Bitmap img = To24bpp(img0))
                    using (Bitmap white = WhitenBackground(img, threshold))
                    {
                        SaveJpeg(white, path, 92);
                    }
                    if (sb.Length > 0) sb.Append("\r\n");
                    sb.Append(path);
                    done++;
                    lblWhitenStatus.Text = "正在处理 " + done + "/" + n + "…";
                    Application.DoEvents();
                }

                whitenOutDir = outDir;
                txtWhitenResult.Text = sb.ToString();
                lblWhitenStatus.Text = "完成：已处理 " + done + " 张，底色变白，文字不动。";
            }
            catch (Exception ex)
            {
                lblWhitenStatus.Text = "处理失败。";
                MessageBox.Show("处理失败：" + ex.Message, "出错", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnOpenWhitenDir_Click(object sender, EventArgs e)
        {
            if (whitenOutDir != "" && Directory.Exists(whitenOutDir))
            {
                Process.Start(whitenOutDir);
            }
            else
            {
                MessageBox.Show("还没有处理结果，先点“开始处理”。", "提示");
            }
        }

        // ============================================================
        // 图像处理
        // ============================================================

        // 转成 24 位真彩色（统一后续处理；透明背景按白色处理）
        private static Bitmap To24bpp(Bitmap src)
        {
            Bitmap dst = new Bitmap(src.Width, src.Height, PixelFormat.Format24bppRgb);
            dst.SetResolution(src.HorizontalResolution, src.VerticalResolution);
            using (Graphics g = Graphics.FromImage(dst))
            {
                g.Clear(Color.White);
                g.DrawImage(src, 0, 0, src.Width, src.Height);
            }
            return dst;
        }

        // 去背景杂色并提亮文字：近白像素直接变纯白，其余按色阶拉伸，不改变分辨率
        private static Bitmap EnhanceText(Bitmap src)
        {
            Bitmap dst = new Bitmap(src.Width, src.Height, PixelFormat.Format24bppRgb);
            Rectangle rect = new Rectangle(0, 0, src.Width, src.Height);
            BitmapData sd = src.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format24bppRgb);
            BitmapData dd = dst.LockBits(rect, ImageLockMode.WriteOnly, PixelFormat.Format24bppRgb);
            int strideS = sd.Stride;
            int strideD = dd.Stride;
            int bytes = strideS * src.Height;
            byte[] sbuf = new byte[bytes];
            byte[] dbuf = new byte[bytes];
            Marshal.Copy(sd.Scan0, sbuf, 0, bytes);
            for (int y = 0; y < src.Height; y++)
            {
                int rs = y * strideS;
                int rd = y * strideD;
                for (int x = 0; x < src.Width; x++)
                {
                    int i = rs + x * 3;
                    int j = rd + x * 3;
                    int b = sbuf[i];
                    int g = sbuf[i + 1];
                    int r = sbuf[i + 2];
                    if (r > 225 && g > 225 && b > 225)
                    {
                        // 背景杂色：直接变纯白
                        dbuf[j] = 255;
                        dbuf[j + 1] = 255;
                        dbuf[j + 2] = 255;
                    }
                    else
                    {
                        // 文字提亮：色阶 [85, 250] 拉伸到 [0, 255]，字更黑、纸更白
                        // （v2 调柔和了：原来是 [110, 245]，对比太硬看着像锐化过深）
                        dbuf[j] = Level(b);
                        dbuf[j + 1] = Level(g);
                        dbuf[j + 2] = Level(r);
                    }
                }
            }
            Marshal.Copy(dbuf, 0, dd.Scan0, bytes);
            src.UnlockBits(sd);
            dst.UnlockBits(dd);
            return dst;
        }

        // 底色变白：只动亮色（纸面阴影、灰底），深色文字原样不动。
        // 亮度 L >= 阈值 -> 纯白；L <= 阈值 - 50 -> 不动；中间按比例往白里推。
        // 注意和分切的 EnhanceText 区别：EnhanceText 的色阶拉伸会把灰色阴影拉得更暗，
        // 这里不拉伸、只往白里推，所以阴影能变白、文字不受影响。
        public static Bitmap WhitenBackground(Bitmap src, int threshold)
        {
            const int feather = 50;
            Bitmap dst = new Bitmap(src.Width, src.Height, PixelFormat.Format24bppRgb);
            Rectangle rect = new Rectangle(0, 0, src.Width, src.Height);
            BitmapData sd = src.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format24bppRgb);
            BitmapData dd = dst.LockBits(rect, ImageLockMode.WriteOnly, PixelFormat.Format24bppRgb);
            int strideS = sd.Stride;
            int strideD = dd.Stride;
            int bytes = strideS * src.Height;
            byte[] sbuf = new byte[bytes];
            byte[] dbuf = new byte[bytes];
            Marshal.Copy(sd.Scan0, sbuf, 0, bytes);
            int low = threshold - feather;
            for (int y = 0; y < src.Height; y++)
            {
                int rs = y * strideS;
                int rd = y * strideD;
                for (int x = 0; x < src.Width; x++)
                {
                    int i = rs + x * 3;
                    int j = rd + x * 3;
                    int b = sbuf[i];
                    int g = sbuf[i + 1];
                    int r = sbuf[i + 2];
                    int lum = (r * 299 + g * 587 + b * 114) / 1000;
                    if (lum >= threshold)
                    {
                        dbuf[j] = 255;
                        dbuf[j + 1] = 255;
                        dbuf[j + 2] = 255;
                    }
                    else if (lum <= low)
                    {
                        dbuf[j] = (byte)b;
                        dbuf[j + 1] = (byte)g;
                        dbuf[j + 2] = (byte)r;
                    }
                    else
                    {
                        // 过渡带：按 (lum - low) / feather 的比例往白里推
                        int f = lum - low;
                        dbuf[j] = (byte)(b + (255 - b) * f / feather);
                        dbuf[j + 1] = (byte)(g + (255 - g) * f / feather);
                        dbuf[j + 2] = (byte)(r + (255 - r) * f / feather);
                    }
                }
            }
            Marshal.Copy(dbuf, 0, dd.Scan0, bytes);
            src.UnlockBits(sd);
            dst.UnlockBits(dd);
            return dst;
        }

        private static byte Level(int v)
        {
            int t = (v - 85) * 255 / (250 - 85);
            if (t < 0) t = 0;
            if (t > 255) t = 255;
            return (byte)t;
        }

        // 按比例缩放放进格子，居中（不变形）
        private static Rectangle FitRect(Rectangle cell, int iw, int ih)
        {
            double s = Math.Min((double)cell.Width / iw, (double)cell.Height / ih);
            int w = (int)(iw * s);
            int h = (int)(ih * s);
            return new Rectangle(cell.X + (cell.Width - w) / 2, cell.Y + (cell.Height - h) / 2, w, h);
        }

        private static void SaveJpeg(Bitmap bmp, string path, long quality)
        {
            ImageCodecInfo codec = null;
            foreach (ImageCodecInfo c in ImageCodecInfo.GetImageEncoders())
            {
                if (c.FormatID == ImageFormat.Jpeg.Guid)
                {
                    codec = c;
                    break;
                }
            }
            EncoderParameters ep = new EncoderParameters(1);
            ep.Param[0] = new EncoderParameter(Encoder.Quality, quality);
            bmp.Save(path, codec, ep);
            ep.Dispose();
        }
    }
}
