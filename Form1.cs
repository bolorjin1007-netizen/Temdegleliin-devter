using System;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
using System.Windows.Forms;

namespace Temdegleliin_devter
{
    public partial class Form1 : Form
    {
        private MenuStrip menuStrip1 = null!;
        private ToolStrip toolStrip1 = null!;
        private TabControl tabControl1 = null!;
        private StatusStrip statusStrip1 = null!;
        private ToolStripStatusLabel lblStatus = null!;
        private ToolStripStatusLabel lblLineCol = null!;
        private PrintDocument printDocument1 = null!;
        private int tabCounter = 1;

        public Form1()
        {
            InitializeUI();
            AddNewTab("Тэмдэглэл");
        }

        private void InitializeUI()
        {
            this.Text = "Тэмдэглэлийн дэвтэр";
            this.Size = new Size(1000, 620);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = Color.White;

            printDocument1 = new PrintDocument();
            printDocument1.PrintPage += PrintDocument1_PrintPage;

            // ================= 1. ДЭЭД ЦЭС (MenuStrip) =================
            menuStrip1 = new MenuStrip
            {
                BackColor = Color.White,
                Font = new Font("Segoe UI", 10F)
            };

            ToolStripMenuItem mnuFile = new ToolStripMenuItem("Файл");
            mnuFile.DropDownItems.Add("Шинэ", null, (s, e) => AddNewTab("Тэмдэглэл " + (++tabCounter)));
            mnuFile.DropDownItems.Add("Нээх", null, OpenFile_Click);
            mnuFile.DropDownItems.Add("Хадгалах", null, SaveFile_Click);
            mnuFile.DropDownItems.Add(new ToolStripSeparator());
            mnuFile.DropDownItems.Add("Хэвлэх", null, PrintFile_Click);
            mnuFile.DropDownItems.Add(new ToolStripSeparator());
            mnuFile.DropDownItems.Add("Гарах", null, (s, e) => this.Close());

            ToolStripMenuItem mnuEdit = new ToolStripMenuItem("Засвар");
            mnuEdit.DropDownItems.Add("Буцаах (Undo)", null, (s, e) => GetCurrentEditor()?.Undo());
            mnuEdit.DropDownItems.Add("Дахих (Redo)", null, (s, e) => GetCurrentEditor()?.Redo());
            mnuEdit.DropDownItems.Add(new ToolStripSeparator());
            mnuEdit.DropDownItems.Add("Хайчлах", null, (s, e) => GetCurrentEditor()?.Cut());
            mnuEdit.DropDownItems.Add("Хуулах", null, (s, e) => GetCurrentEditor()?.Copy());
            mnuEdit.DropDownItems.Add("Буулгах", null, (s, e) => GetCurrentEditor()?.Paste());
            mnuEdit.DropDownItems.Add(new ToolStripSeparator());
            mnuEdit.DropDownItems.Add("Хайх", null, FindText_Click);
            mnuEdit.DropDownItems.Add("Бүгдийг сонгох", null, (s, e) => GetCurrentEditor()?.SelectAll());

            ToolStripMenuItem mnuView = new ToolStripMenuItem("Үзэх");
            mnuView.DropDownItems.Add("Фонт солих", null, ChangeFont_Click);
            mnuView.DropDownItems.Add("Томруулах (+)", null, (s, e) => ZoomEditor(0.1f));
            mnuView.DropDownItems.Add("Жижигрүүлэх (-)", null, (s, e) => ZoomEditor(-0.1f));

            ToolStripMenuItem mnuWebApp = new ToolStripMenuItem("Вэб Апп");
            mnuWebApp.DropDownItems.Add("Google хайлт", null, (s, e) =>
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("https://www.google.com") { UseShellExecute = true }));

            ToolStripMenuItem mnuWindow = new ToolStripMenuItem("Цонх");
            mnuWindow.DropDownItems.Add("Шинэ таб нээх", null, (s, e) => AddNewTab("Тэмдэглэл " + (++tabCounter)));
            mnuWindow.DropDownItems.Add("Одоогийн табыг хаах", null, CloseCurrentTab_Click);

            ToolStripMenuItem mnuHelp = new ToolStripMenuItem("Тусламж");
            mnuHelp.DropDownItems.Add("Миний мэдээлэл (About)", null, ShowAbout_Click);

            ToolStripMenuItem mnuOther = new ToolStripMenuItem("Бусад");
            mnuOther.DropDownItems.Add("Огноо, цаг оруулах", null, (s, e) =>
                GetCurrentEditor()?.AppendText(DateTime.Now.ToString("yyyy-MM-dd HH:mm")));

            menuStrip1.Items.AddRange(new ToolStripItem[] { mnuFile, mnuEdit, mnuView, mnuWebApp, mnuWindow, mnuHelp, mnuOther });

            // ================= 2. ХЭРЭГСЛИЙН МӨР (ToolStrip) =================
            toolStrip1 = new ToolStrip
            {
                BackColor = Color.White,
                GripStyle = ToolStripGripStyle.Hidden,
                Font = new Font("Segoe UI", 9.5F),
                Padding = new Padding(5, 2, 5, 2)
            };

            toolStrip1.Items.Add(new ToolStripButton("Шинэ", null, (s, e) => AddNewTab("Тэмдэглэл " + (++tabCounter))));
            toolStrip1.Items.Add(new ToolStripButton("Нээх", null, OpenFile_Click));
            toolStrip1.Items.Add(new ToolStripButton("Хадгалах", null, SaveFile_Click));
            toolStrip1.Items.Add(new ToolStripSeparator());
            toolStrip1.Items.Add(new ToolStripButton("Хэвлэх", null, PrintFile_Click));
            toolStrip1.Items.Add(new ToolStripSeparator());
            toolStrip1.Items.Add(new ToolStripButton("Хайчлах", null, (s, e) => GetCurrentEditor()?.Cut()));
            toolStrip1.Items.Add(new ToolStripButton("Хуулах", null, (s, e) => GetCurrentEditor()?.Copy()));
            toolStrip1.Items.Add(new ToolStripButton("Буулгах", null, (s, e) => GetCurrentEditor()?.Paste()));
            toolStrip1.Items.Add(new ToolStripSeparator());
            toolStrip1.Items.Add(new ToolStripButton("↶", null, (s, e) => GetCurrentEditor()?.Undo()) { ToolTipText = "Буцаах" });
            toolStrip1.Items.Add(new ToolStripButton("↷", null, (s, e) => GetCurrentEditor()?.Redo()) { ToolTipText = "Дахих" });
            toolStrip1.Items.Add(new ToolStripSeparator());
            toolStrip1.Items.Add(new ToolStripButton("Хайх", null, FindText_Click));

            ToolStripButton btnMyInfo = new ToolStripButton("Миний мэдээлэл", null, ShowAbout_Click)
            {
                Alignment = ToolStripItemAlignment.Right
            };
            toolStrip1.Items.Add(btnMyInfo);

            // ================= 3. ДОТРОХ ТАБ ХЭСЭГ (TabControl) =================
            tabControl1 = new TabControl
            {
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 9.5F)
            };
            tabControl1.SelectedIndexChanged += (s, e) => UpdateCursorPosition();

            // ================= 4. ДООД ТӨЛӨВИЙН МӨР (StatusStrip) =================
            statusStrip1 = new StatusStrip
            {
                BackColor = Color.WhiteSmoke
            };

            lblStatus = new ToolStripStatusLabel("Ready")
            {
                Spring = true,
                TextAlign = ContentAlignment.MiddleLeft
            };

            lblLineCol = new ToolStripStatusLabel("Line: 1 Багана: 1")
            {
                TextAlign = ContentAlignment.MiddleRight
            };

            statusStrip1.Items.Add(lblStatus);
            statusStrip1.Items.Add(lblLineCol);

            this.Controls.Add(tabControl1);
            this.Controls.Add(toolStrip1);
            this.Controls.Add(menuStrip1);
            this.Controls.Add(statusStrip1);
            this.MainMenuStrip = menuStrip1;
        }

        private void AddNewTab(string title)
        {
            TabPage tabPage = new TabPage(title) { BackColor = Color.White };

            RichTextBox rtb = new RichTextBox
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.None,
                Font = new Font("Segoe UI", 11F),
                AcceptsTab = true
            };

            rtb.SelectionChanged += (s, e) => UpdateCursorPosition();
            rtb.TextChanged += (s, e) => lblStatus.Text = "Бичиж байна...";

            tabPage.Controls.Add(rtb);
            tabControl1.TabPages.Add(tabPage);
            tabControl1.SelectedTab = tabPage;
            rtb.Focus();
            UpdateCursorPosition();
        }

        private RichTextBox? GetCurrentEditor()
        {
            if (tabControl1.SelectedTab != null && tabControl1.SelectedTab.Controls.Count > 0)
                return tabControl1.SelectedTab.Controls[0] as RichTextBox;
            return null;
        }

        private void UpdateCursorPosition()
        {
            RichTextBox? rtb = GetCurrentEditor();
            if (rtb == null) return;

            int index = rtb.SelectionStart;
            int line = rtb.GetLineFromCharIndex(index) + 1;
            int firstCharIndex = rtb.GetFirstCharIndexOfCurrentLine();
            int col = index - firstCharIndex + 1;

            lblLineCol.Text = $"Line: {line} Багана: {col}";
            lblStatus.Text = "Ready";
        }

        private void OpenFile_Click(object? sender, EventArgs e)
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Filter = "Текст файл (*.txt)|*.txt|Rich Text (*.rtf)|*.rtf|Бүх файл (*.*)|*.*";
                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    AddNewTab(Path.GetFileName(ofd.FileName));
                    RichTextBox? rtb = GetCurrentEditor();
                    if (rtb == null) return;

                    if (Path.GetExtension(ofd.FileName).ToLower() == ".rtf")
                        rtb.LoadFile(ofd.FileName, RichTextBoxStreamType.RichText);
                    else
                        rtb.Text = File.ReadAllText(ofd.FileName);

                    if (tabControl1.SelectedTab != null)
                        tabControl1.SelectedTab.Tag = ofd.FileName;

                    lblStatus.Text = "Файл нээгдлээ: " + Path.GetFileName(ofd.FileName);
                }
            }
        }

        private void SaveFile_Click(object? sender, EventArgs e)
        {
            RichTextBox? rtb = GetCurrentEditor();
            if (rtb == null || tabControl1.SelectedTab == null) return;

            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Filter = "Текст файл (*.txt)|*.txt|Rich Text (*.rtf)|*.rtf";
                sfd.FileName = tabControl1.SelectedTab.Text;
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    if (Path.GetExtension(sfd.FileName).ToLower() == ".rtf")
                        rtb.SaveFile(sfd.FileName, RichTextBoxStreamType.RichText);
                    else
                        File.WriteAllText(sfd.FileName, rtb.Text);

                    tabControl1.SelectedTab.Text = Path.GetFileName(sfd.FileName);
                    lblStatus.Text = "Амжилттай хадгалагдлаа";
                }
            }
        }

        private void PrintFile_Click(object? sender, EventArgs e)
        {
            if (GetCurrentEditor() == null) return;
            using (PrintDialog pd = new PrintDialog())
            {
                pd.Document = printDocument1;
                if (pd.ShowDialog() == DialogResult.OK)
                    printDocument1.Print();
            }
        }

        private void PrintDocument1_PrintPage(object sender, PrintPageEventArgs e)
        {
            RichTextBox? rtb = GetCurrentEditor();
            if (rtb != null && e.Graphics != null)
                e.Graphics.DrawString(rtb.Text, rtb.Font, Brushes.Black, e.MarginBounds);
        }

        private void FindText_Click(object? sender, EventArgs e)
        {
            RichTextBox? rtb = GetCurrentEditor();
            if (rtb == null) return;

            Form findDialog = new Form
            {
                Text = "Хайх",
                Size = new Size(340, 130),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false
            };

            TextBox txtSearch = new TextBox { Location = new Point(15, 18), Width = 200 };
            Button btnFind = new Button { Text = "Хайх", Location = new Point(225, 16), Width = 80 };

            btnFind.Click += (s, args) =>
            {
                if (string.IsNullOrEmpty(txtSearch.Text)) return;
                int start = rtb.SelectionStart + rtb.SelectionLength;
                int idx = rtb.Find(txtSearch.Text, start, RichTextBoxFinds.None);
                if (idx == -1) idx = rtb.Find(txtSearch.Text, 0, RichTextBoxFinds.None);

                if (idx != -1)
                {
                    rtb.Select(idx, txtSearch.Text.Length);
                    rtb.Focus();
                }
                else
                {
                    MessageBox.Show("Хайсан үг олдсонгүй.", "Хайлт", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            };

            findDialog.Controls.Add(txtSearch);
            findDialog.Controls.Add(btnFind);
            findDialog.AcceptButton = btnFind;
            findDialog.ShowDialog(this);
        }

        private void ChangeFont_Click(object? sender, EventArgs e)
        {
            RichTextBox? rtb = GetCurrentEditor();
            if (rtb == null) return;

            using (FontDialog fd = new FontDialog())
            {
                fd.Font = rtb.Font;
                if (fd.ShowDialog() == DialogResult.OK)
                    rtb.Font = fd.Font;
            }
        }

        private void ZoomEditor(float delta)
        {
            RichTextBox? rtb = GetCurrentEditor();
            if (rtb == null) return;
            float newZoom = rtb.ZoomFactor + delta;
            if (newZoom >= 0.5f && newZoom <= 4.0f)
                rtb.ZoomFactor = newZoom;
        }

        private void CloseCurrentTab_Click(object? sender, EventArgs e)
        {
            if (tabControl1.TabPages.Count > 1 && tabControl1.SelectedTab != null)
                tabControl1.TabPages.Remove(tabControl1.SelectedTab);
        }

        private void ShowAbout_Click(object? sender, EventArgs e)
        {
            using (AboutForm about = new AboutForm())
            {
                about.ShowDialog(this);
            }
        }
    }

    // ================= ABOUT ЦОНХНЫ КЛАСС =================
    public class AboutForm : Form
    {
        public AboutForm()
        {
            this.Text = "About";
            this.Size = new Size(440, 440);
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.BackColor = Color.FromArgb(0, 128, 128);

            string infoText = string.Join(Environment.NewLine, new[]
            {
                "Тэмдэглэлийн дэвтэр",
                "",
                "Version 1.0",
                "",
                "Copyright : © 2026",
                "",
                "Хичээл: VS програмчлал",
                "Оюутан: Г.Болоржин",
                "Оюутны код: M.IT24D039",
                "",
                "Анги: МЗБ 3-р курс"
            });

            Label lblInfo = new Label
            {
                Location = new Point(45, 25),
                Size = new Size(340, 295),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 13.5F, FontStyle.Regular),
                Text = infoText
            };

            Button btnOk = new Button
            {
                Text = "OK",
                Location = new Point(35, 335),
                Size = new Size(355, 36),
                ForeColor = Color.White,
                BackColor = Color.FromArgb(0, 115, 115),
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10F, FontStyle.Regular),
                Cursor = Cursors.Hand
            };
            btnOk.FlatAppearance.BorderColor = Color.White;
            btnOk.FlatAppearance.BorderSize = 1;
            btnOk.Click += (s, e) => this.Close();

            this.Controls.Add(lblInfo);
            this.Controls.Add(btnOk);
            this.AcceptButton = btnOk;
        }
    }
}