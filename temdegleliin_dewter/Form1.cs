using System;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
using System.Windows.Forms;

namespace temdegleliin_dewter
{
    public partial class Form1 : Form
    {
        private MenuStrip menuStrip1;
        private ToolStrip toolStrip1;
        private TabControl tabControl1;
        private StatusStrip statusStrip1;
        private ToolStripStatusLabel lblStatus;
        private ToolStripStatusLabel lblRowLabel;
        private ToolStripStatusLabel lblColLabel;
        private ToolStripStatusLabel lblLineLabel;

        private int untitledCount = 1;
        private string lastSearchText = "";
        private int lastSearchIndex = 0;
        private PrintDocument printDoc = new PrintDocument();
        private string textToPrint = "";

        public Form1()
        {
            InitializeComponent();
            BuildUI();
            InitializeEditor();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            UpdateCursorPosition();
        }

        private void BuildUI()
        {
            this.Text = "Тэмдэглэлийн дэвтэр [ Тэмдэглэл ]";
            this.Size = new Size(980, 620);
            this.MinimumSize = new Size(800, 500);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.KeyPreview = true;

            this.KeyDown += (s, e) =>
            {
                if (e.Control && e.KeyCode == Keys.N)
                {
                    NewDocument();
                    e.SuppressKeyPress = true;
                }
            };

            // 1. StatusStrip (Доод мөр)
            statusStrip1 = new StatusStrip
            {
                BackColor = Color.FromArgb(240, 240, 240)
            };
            lblStatus = new ToolStripStatusLabel("Ready")
            {
                Spring = true,
                TextAlign = ContentAlignment.MiddleLeft
            };
            lblRowLabel = new ToolStripStatusLabel("Мөр:") { Width = 110, TextAlign = ContentAlignment.MiddleLeft };
            lblColLabel = new ToolStripStatusLabel("Багана:") { Width = 120, TextAlign = ContentAlignment.MiddleLeft };
            lblLineLabel = new ToolStripStatusLabel("Line : 1") { Width = 130, TextAlign = ContentAlignment.MiddleLeft };

            statusStrip1.Items.AddRange(new ToolStripItem[]
            {
                lblStatus, lblRowLabel, lblColLabel, lblLineLabel
            });

            // 2. TabControl (Төв хэсэг)
            tabControl1 = new TabControl
            {
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 9.5F)
            };
            tabControl1.SelectedIndexChanged += (s, e) =>
            {
                UpdateWindowTitle();
                UpdateCursorPosition();
                var activeEditor = GetActiveEditorPanel();
                activeEditor?.InvalidateAll();
            };

            // 3. ToolStrip (Хэрэгслийн самбар)
            toolStrip1 = new ToolStrip
            {
                GripStyle = ToolStripGripStyle.Hidden,
                BackColor = Color.FromArgb(245, 246, 248)
            };

            ToolStripButton btnNew = new ToolStripButton("📄") { ToolTipText = "Шинэ таб (Ctrl+N)" };
            ToolStripButton btnOpen = new ToolStripButton("📂") { ToolTipText = "Нээх" };
            ToolStripButton btnSave = new ToolStripButton("💾") { ToolTipText = "Хадгалах" };
            ToolStripButton btnSaveAll = new ToolStripButton("🖫") { ToolTipText = "Хадгалах бол..." };
            ToolStripButton btnPrint = new ToolStripButton("🖨") { ToolTipText = "Хэвлэх" };

            ToolStripButton btnCut = new ToolStripButton("✂") { ToolTipText = "Хайчлах" };
            ToolStripButton btnCopy = new ToolStripButton("📋") { ToolTipText = "Хуулах" };
            ToolStripButton btnPaste = new ToolStripButton("📌") { ToolTipText = "Буулгах" };

            ToolStripButton btnUndo = new ToolStripButton("↶") { ToolTipText = "Буцаах" };
            ToolStripButton btnRedo = new ToolStripButton("↷") { ToolTipText = "Дахин хийх" };
            ToolStripButton btnFind = new ToolStripButton("🔍") { ToolTipText = "Хайх" };
            ToolStripButton btnFont = new ToolStripButton("🔤") { ToolTipText = "Фонт" };
            ToolStripButton btnCloseTab = new ToolStripButton("✖") { ToolTipText = "Таб хаах" };

            btnNew.Click += (s, e) => NewDocument();
            btnOpen.Click += (s, e) => OpenDocument();
            btnSave.Click += (s, e) => SaveDocument(false);
            btnSaveAll.Click += (s, e) => SaveDocument(true);
            btnPrint.Click += (s, e) => PrintDocumentAction();
            btnCut.Click += (s, e) => CutText();
            btnCopy.Click += (s, e) => CopyText();
            btnPaste.Click += (s, e) => PasteText();
            btnUndo.Click += (s, e) => UndoText();
            btnRedo.Click += (s, e) => RedoText();
            btnFind.Click += (s, e) => FindText();
            btnFont.Click += (s, e) => ChangeFont();
            btnCloseTab.Click += (s, e) => CloseCurrentTab();

            toolStrip1.Items.AddRange(new ToolStripItem[]
            {
                btnNew, btnOpen, btnSave, btnSaveAll, btnPrint,
                new ToolStripSeparator(),
                btnCut, btnCopy, btnPaste,
                new ToolStripSeparator(),
                btnUndo, btnRedo, btnFind, btnFont, btnCloseTab
            });

            // 4. MenuStrip (Цэсийн мөр)
            menuStrip1 = new MenuStrip
            {
                BackColor = Color.FromArgb(245, 246, 248)
            };

            ToolStripMenuItem mFile = new ToolStripMenuItem("Файл");
            mFile.DropDownItems.Add("Шинэ", null, (s, e) => NewDocument());
            mFile.DropDownItems.Add("Нээх...", null, (s, e) => OpenDocument());
            mFile.DropDownItems.Add("Хадгалах", null, (s, e) => SaveDocument(false));
            mFile.DropDownItems.Add("Хадгалах бол...", null, (s, e) => SaveDocument(true));
            mFile.DropDownItems.Add(new ToolStripSeparator());
            mFile.DropDownItems.Add("Хэвлэх...", null, (s, e) => PrintDocumentAction());
            mFile.DropDownItems.Add(new ToolStripSeparator());
            mFile.DropDownItems.Add("Гарах", null, (s, e) => ExitApplication());

            ToolStripMenuItem mEdit = new ToolStripMenuItem("Засвар");
            mEdit.DropDownItems.Add("Буцаах", null, (s, e) => UndoText());
            mEdit.DropDownItems.Add("Дахин хийх", null, (s, e) => RedoText());
            mEdit.DropDownItems.Add(new ToolStripSeparator());
            mEdit.DropDownItems.Add("Хайчлах", null, (s, e) => CutText());
            mEdit.DropDownItems.Add("Хуулах", null, (s, e) => CopyText());
            mEdit.DropDownItems.Add("Буулгах", null, (s, e) => PasteText());
            mEdit.DropDownItems.Add(new ToolStripSeparator());
            mEdit.DropDownItems.Add("Бүгдийг сонгох", null, (s, e) => SelectAllText());
            mEdit.DropDownItems.Add("Хайх...", null, (s, e) => FindText());

            ToolStripMenuItem mView = new ToolStripMenuItem("Үзэх");
            mView.DropDownItems.Add("Фонт сонгох...", null, (s, e) => ChangeFont());
            mView.DropDownItems.Add("Шинэ таб", null, (s, e) => NewDocument());
            mView.DropDownItems.Add("Одоогийн табыг хаах", null, (s, e) => CloseCurrentTab());

            ToolStripMenuItem mWeb = new ToolStripMenuItem("Вэб Апп");
            mWeb.DropDownItems.Add("Мэдээлэл", null, (s, e) =>
                MessageBox.Show("Вэб Апп модуль идэвхтэй.", "Вэб Апп", MessageBoxButtons.OK, MessageBoxIcon.Information));

            ToolStripMenuItem mWindow = new ToolStripMenuItem("Цонх");
            mWindow.DropDownItems.Add("Шинэ цонх нээх", null, (s, e) =>
            {
                Form1 win = new Form1();
                win.Show();
            });

            ToolStripMenuItem mHelp = new ToolStripMenuItem("Тусламж");
            mHelp.DropDownItems.Add("Тусламжийн мэдээлэл", null, (s, e) =>
                MessageBox.Show("Тэмдэглэлийн дэвтэр програмын тусламж.", "Тусламж", MessageBoxButtons.OK, MessageBoxIcon.Information));

            ToolStripMenuItem mOther = new ToolStripMenuItem("Бусад");
            mOther.DropDownItems.Add("Мөр, багана шинэчлэх", null, (s, e) => UpdateCursorPosition());

            // "Бусад"-ын ард "Миний мэдээлэл" цэс үүсгээд дарахад ягаан карт гаргана
            ToolStripMenuItem mMyInfo = new ToolStripMenuItem("Миний мэдээлэл");
            mMyInfo.Click += (s, e) => ShowAboutCard();

            menuStrip1.Items.AddRange(new ToolStripItem[]
            {
                mFile, mEdit, mView, mWeb, mWindow, mHelp, mOther, mMyInfo
            });

            // Dock дараалал: Fill-ийг хамгийн сүүлд нэмнэ
            this.Controls.Add(tabControl1);
            this.Controls.Add(toolStrip1);
            this.Controls.Add(menuStrip1);
            this.Controls.Add(statusStrip1);

            this.MainMenuStrip = menuStrip1;
        }

        private void InitializeEditor()
        {
            if (tabControl1.TabPages.Count == 0)
            {
                AddNewTab("windows1", "Энд текстээ бичнэ", null, isPlaceholder: true);
                AddNewTab("Тэмдэглэл", "", null, isPlaceholder: false);
                tabControl1.SelectedIndex = 1;
            }

            lblStatus.Text = "Ready";
            UpdateWindowTitle();
            UpdateCursorPosition();

            printDoc.PrintPage -= PrintDoc_PrintPage;
            printDoc.PrintPage += PrintDoc_PrintPage;
        }

        private void UpdateWindowTitle()
        {
            string currentTabName = tabControl1?.SelectedTab?.Text?.TrimEnd('*') ?? "Тэмдэглэл";
            this.Text = $"Тэмдэглэлийн дэвтэр [ {currentTabName} ]";
        }

        public void AddNewTab(string title, string content, string filePath, bool isPlaceholder = false)
        {
            TabPage tab = new TabPage(title)
            {
                Tag = filePath,
                Padding = new Padding(0)
            };

            EditorPageControl editor = new EditorPageControl(content, isPlaceholder);
            editor.Dock = DockStyle.Fill;

            editor.TextBox.TextChanged += (s, e) =>
            {
                if (!editor.IsPlaceholder && !tab.Text.EndsWith("*"))
                {
                    tab.Text += "*";
                }
                editor.InvalidateAll();
                UpdateCursorPosition();
            };

            editor.TextBox.SelectionChanged += (s, e) =>
            {
                editor.InvalidateAll();
                UpdateCursorPosition();
            };

            editor.TextBox.KeyUp += (s, e) =>
            {
                editor.InvalidateAll();
                UpdateCursorPosition();
            };

            editor.TextBox.MouseUp += (s, e) =>
            {
                editor.InvalidateAll();
                UpdateCursorPosition();
            };

            tab.Controls.Add(editor);
            tabControl1.TabPages.Add(tab);
            tabControl1.SelectedTab = tab;
            editor.TextBox.Focus();
        }

        public void CloseCurrentTab()
        {
            if (tabControl1.TabPages.Count == 0) return;

            TabPage currentTab = tabControl1.SelectedTab;
            if (currentTab != null && currentTab.Text.EndsWith("*"))
            {
                DialogResult res = MessageBox.Show(
                    $"\"{currentTab.Text.TrimEnd('*')}\" баримтыг хадгалах уу?",
                    "Хадгалах",
                    MessageBoxButtons.YesNoCancel,
                    MessageBoxIcon.Question
                );

                if (res == DialogResult.Cancel) return;
                if (res == DialogResult.Yes && !SaveDocument(false)) return;
            }

            tabControl1.TabPages.Remove(currentTab);
            if (tabControl1.TabPages.Count == 0)
            {
                AddNewTab("Тэмдэглэл" + (++untitledCount), "", null);
            }
            UpdateWindowTitle();
            UpdateCursorPosition();
        }

        private EditorPageControl GetActiveEditorPanel()
        {
            if (tabControl1?.SelectedTab == null) return null;
            foreach (Control c in tabControl1.SelectedTab.Controls)
            {
                if (c is EditorPageControl epc)
                    return epc;
            }
            return null;
        }

        public RichTextBox GetActiveRichTextBox()
        {
            return GetActiveEditorPanel()?.TextBox;
        }

        public void UpdateCursorPosition()
        {
            RichTextBox rtb = GetActiveRichTextBox();
            if (rtb == null || lblRowLabel == null) return;

            int index = rtb.SelectionStart;
            int line = rtb.GetLineFromCharIndex(index) + 1;
            int firstCharInLine = rtb.GetFirstCharIndexFromLine(line - 1);
            int col = index - firstCharInLine + 1;

            lblRowLabel.Text = $"Мөр: {line}";
            lblColLabel.Text = $"Багана: {col}";
            lblLineLabel.Text = $"Line : {line}";
        }

        public void NewDocument()
        {
            untitledCount++;
            AddNewTab("Тэмдэглэл" + untitledCount, "", null);
            lblStatus.Text = $"Шинэ таб үүслээ: Тэмдэглэл{untitledCount}";
            UpdateWindowTitle();
        }

        public void OpenDocument()
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Filter = "Text Files (*.txt)|*.txt|Rich Text Format (*.rtf)|*.rtf|All Files (*.*)|*.*";
                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    string content = File.ReadAllText(ofd.FileName);
                    string title = Path.GetFileName(ofd.FileName);
                    AddNewTab(title, content, ofd.FileName);
                    lblStatus.Text = $"Нээсэн: {title}";
                    UpdateWindowTitle();
                }
            }
        }

        public bool SaveDocument(bool saveAs = false)
        {
            TabPage tab = tabControl1?.SelectedTab;
            RichTextBox rtb = GetActiveRichTextBox();
            if (tab == null || rtb == null) return false;

            string path = tab.Tag as string;

            if (saveAs || string.IsNullOrEmpty(path))
            {
                using (SaveFileDialog sfd = new SaveFileDialog())
                {
                    sfd.Filter = "Text Files (*.txt)|*.txt|Rich Text Format (*.rtf)|*.rtf|All Files (*.*)|*.*";
                    sfd.FileName = tab.Text.TrimEnd('*') + ".txt";
                    if (sfd.ShowDialog() != DialogResult.OK) return false;
                    path = sfd.FileName;
                }
            }

            File.WriteAllText(path, rtb.Text);
            tab.Tag = path;
            tab.Text = Path.GetFileName(path);
            lblStatus.Text = $"Хадгалсан: {tab.Text}";
            UpdateWindowTitle();
            return true;
        }

        public void PrintDocumentAction()
        {
            RichTextBox rtb = GetActiveRichTextBox();
            if (rtb == null) return;

            textToPrint = rtb.Text;
            using (PrintDialog pd = new PrintDialog())
            {
                pd.Document = printDoc;
                if (pd.ShowDialog() == DialogResult.OK)
                {
                    printDoc.Print();
                }
            }
        }

        private void PrintDoc_PrintPage(object sender, PrintPageEventArgs e)
        {
            RichTextBox rtb = GetActiveRichTextBox();
            Font font = rtb?.Font ?? new Font("Consolas", 11F);
            e.Graphics.DrawString(textToPrint, font, Brushes.Black, e.MarginBounds);
        }

        public void ExitApplication()
        {
            this.Close();
        }

        public void UndoText() => GetActiveRichTextBox()?.Undo();
        public void RedoText() => GetActiveRichTextBox()?.Redo();
        public void CutText() => GetActiveRichTextBox()?.Cut();
        public void CopyText() => GetActiveRichTextBox()?.Copy();
        public void PasteText() => GetActiveRichTextBox()?.Paste();
        public void SelectAllText() => GetActiveRichTextBox()?.SelectAll();

        public void ChangeFont()
        {
            RichTextBox rtb = GetActiveRichTextBox();
            if (rtb == null) return;

            using (FontDialog fd = new FontDialog())
            {
                fd.Font = rtb.Font;
                if (fd.ShowDialog() == DialogResult.OK)
                {
                    rtb.Font = fd.Font;
                    GetActiveEditorPanel()?.InvalidateAll();
                    lblStatus.Text = $"Фонт: {fd.Font.Name}, {fd.Font.Size}pt";
                }
            }
        }

        public void FindText()
        {
            RichTextBox rtb = GetActiveRichTextBox();
            if (rtb == null) return;

            using (Form findForm = new Form())
            {
                findForm.Text = "Хайх";
                findForm.Size = new Size(340, 130);
                findForm.StartPosition = FormStartPosition.CenterParent;
                findForm.FormBorderStyle = FormBorderStyle.FixedDialog;
                findForm.MaximizeBox = false;
                findForm.MinimizeBox = false;

                TextBox txtFind = new TextBox { Left = 15, Top = 15, Width = 295, Text = lastSearchText };
                Button btnFindNext = new Button { Text = "Дараахийг олох", Left = 200, Top = 50, Width = 110 };

                btnFindNext.Click += (s, e) =>
                {
                    if (string.IsNullOrEmpty(txtFind.Text)) return;

                    if (txtFind.Text != lastSearchText)
                    {
                        lastSearchText = txtFind.Text;
                        lastSearchIndex = 0;
                    }

                    int foundIndex = rtb.Text.IndexOf(lastSearchText, lastSearchIndex, StringComparison.OrdinalIgnoreCase);
                    if (foundIndex >= 0)
                    {
                        rtb.Focus();
                        rtb.Select(foundIndex, lastSearchText.Length);
                        rtb.ScrollToCaret();
                        lastSearchIndex = foundIndex + lastSearchText.Length;
                    }
                    else
                    {
                        MessageBox.Show("Хайлтын илэрц олдсонгүй.", "Хайх", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        lastSearchIndex = 0;
                    }
                };

                findForm.Controls.Add(txtFind);
                findForm.Controls.Add(btnFindNext);
                findForm.AcceptButton = btnFindNext;
                findForm.ShowDialog(this);
            }
        }

        // --- ЯГААН ӨНГӨТЭЙ МИНИЙ МЭДЭЭЛЭЛ КАРТ ---
        public void ShowAboutCard()
        {
            Control existing = this.Controls["pnlAboutCard"];
            if (existing != null)
            {
                this.Controls.Remove(existing);
                existing.Dispose();
                return;
            }

            Color pinkMain = Color.FromArgb(219, 112, 147); // Ягаан өнгө (PaleVioletRed / Pink)
            Color pinkDark = Color.FromArgb(176, 68, 108);

            Panel card = new Panel
            {
                Name = "pnlAboutCard",
                BackColor = pinkMain,
                Size = new Size(440, 320),
                Location = new Point(
                    Math.Max(20, (this.ClientSize.Width - 440) / 2),
                    Math.Max(60, (this.ClientSize.Height - 320) / 2)
                )
            };

            Panel headerBar = new Panel
            {
                BackColor = Color.FromArgb(255, 240, 245),
                Dock = DockStyle.Top,
                Height = 30
            };

            Label lblHeader = new Label
            {
                Text = "Миний мэдээлэл",
                ForeColor = Color.FromArgb(40, 40, 40),
                Font = new Font("Segoe UI", 9.5F, FontStyle.Regular),
                AutoSize = true,
                Location = new Point(20, 6)
            };

            Button btnCloseX = new Button
            {
                Text = "✕",
                ForeColor = Color.FromArgb(40, 40, 40),
                BackColor = Color.Transparent,
                FlatStyle = FlatStyle.Flat,
                Size = new Size(30, 28),
                Location = new Point(card.Width - 34, 1),
                Cursor = Cursors.Hand
            };
            btnCloseX.FlatAppearance.BorderSize = 0;
            btnCloseX.Click += (s, e) =>
            {
                this.Controls.Remove(card);
                card.Dispose();
            };

            headerBar.Controls.Add(lblHeader);
            headerBar.Controls.Add(btnCloseX);
            card.Controls.Add(headerBar);

            Label lblTitle = new Label
            {
                Text = "Тэмдэглэлийн дэвтэр",
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 16F, FontStyle.Regular),
                AutoSize = true,
                Location = new Point(44, 46)
            };

            Label lblVersion = new Label
            {
                Text = "Version  1.0",
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 12F, FontStyle.Regular),
                AutoSize = true,
                Location = new Point(56, 94)
            };

            Label lblCopyright = new Label
            {
                Text = "Copyright : © 2019  МЗБ-3 (МУБИС)",
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 11.5F, FontStyle.Regular),
                AutoSize = true,
                Location = new Point(56, 134)
            };

            Label lblRights = new Label
            {
                Text = "All rights reserved",
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 11F, FontStyle.Regular),
                AutoSize = true,
                Location = new Point(66, 168)
            };

            Label lblStudent = new Label
            {
                Text = "Оюутан: Цэрэндулам",
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 11F, FontStyle.Regular),
                AutoSize = true,
                Location = new Point(66, 200)
            };

            Label lblCode = new Label
            {
                Text = "Оюутны код: M.IT24D041",
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 11F, FontStyle.Regular),
                AutoSize = true,
                Location = new Point(66, 228)
            };

            Button btnOk = new Button
            {
                Text = "OK",
                ForeColor = Color.White,
                BackColor = pinkDark,
                FlatStyle = FlatStyle.Flat,
                Size = new Size(105, 34),
                Location = new Point(285, 256),
                Cursor = Cursors.Hand
            };
            btnOk.FlatAppearance.BorderColor = Color.White;
            btnOk.Click += (s, e) =>
            {
                this.Controls.Remove(card);
                card.Dispose();
            };

            card.Controls.AddRange(new Control[]
            {
                lblTitle, lblVersion, lblCopyright, lblRights, lblStudent, lblCode, btnOk
            });

            this.Controls.Add(card);
            card.BringToFront();
        }

        private class EditorPageControl : UserControl
        {
            private Panel gutterPanel;
            public RichTextBox TextBox { get; private set; }
            public bool IsPlaceholder { get; private set; }

            public EditorPageControl(string initialText, bool isPlaceholder)
            {
                this.IsPlaceholder = isPlaceholder;

                gutterPanel = new Panel
                {
                    Dock = DockStyle.Left,
                    Width = 34,
                    BackColor = Color.FromArgb(232, 240, 232)
                };
                gutterPanel.Paint += GutterPanel_Paint;

                TextBox = new RichTextBox
                {
                    Dock = DockStyle.Fill,
                    Font = new Font("Consolas", 11.5F),
                    BorderStyle = BorderStyle.None,
                    AcceptsTab = true,
                    WordWrap = false,
                    Text = initialText,
                    ForeColor = isPlaceholder ? Color.FromArgb(80, 80, 80) : Color.Black
                };

                TextBox.Enter += (s, e) =>
                {
                    if (IsPlaceholder)
                    {
                        IsPlaceholder = false;
                        TextBox.Text = "";
                        TextBox.ForeColor = Color.Black;
                    }
                    InvalidateAll();
                };

                TextBox.VScroll += (s, e) => InvalidateAll();
                TextBox.Paint += TextBox_Paint;

                this.Controls.Add(TextBox);
                this.Controls.Add(gutterPanel);
            }

            public void InvalidateAll()
            {
                gutterPanel.Invalidate();
                TextBox.Invalidate();
            }

            private void GutterPanel_Paint(object sender, PaintEventArgs e)
            {
                int firstChar = TextBox.GetCharIndexFromPosition(new Point(0, 0));
                int firstLine = TextBox.GetLineFromCharIndex(firstChar);
                int currentLine = TextBox.GetLineFromCharIndex(TextBox.SelectionStart);
                int totalLines = Math.Max(1, TextBox.Lines.Length);
                int lineHeight = TextBox.Font.Height;

                for (int i = firstLine; i < totalLines; i++)
                {
                    int y = TextBox.GetPositionFromCharIndex(TextBox.GetFirstCharIndexFromLine(i)).Y;
                    if (y > gutterPanel.Height) break;

                    if (i == currentLine)
                    {
                        using (SolidBrush activeBrush = new SolidBrush(Color.FromArgb(198, 224, 198)))
                        {
                            e.Graphics.FillRectangle(activeBrush, 0, y, gutterPanel.Width, lineHeight);
                        }
                    }

                    using (SolidBrush numBrush = new SolidBrush(Color.FromArgb(60, 60, 60)))
                    {
                        e.Graphics.DrawString((i + 1).ToString(), TextBox.Font, numBrush, 6, y);
                    }
                }
            }

            private void TextBox_Paint(object sender, PaintEventArgs e)
            {
                int currentLine = TextBox.GetLineFromCharIndex(TextBox.SelectionStart);
                int firstCharOfLine = TextBox.GetFirstCharIndexFromLine(currentLine);
                if (firstCharOfLine < 0) return;

                int y = TextBox.GetPositionFromCharIndex(firstCharOfLine).Y;
                int lineHeight = TextBox.Font.Height;

                using (SolidBrush lineHighlight = new SolidBrush(Color.FromArgb(28, 140, 210, 120)))
                {
                    e.Graphics.FillRectangle(lineHighlight, 0, y, TextBox.ClientSize.Width, lineHeight);
                }
            }
        }
    }
}