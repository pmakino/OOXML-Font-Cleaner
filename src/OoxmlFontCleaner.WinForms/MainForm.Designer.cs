#nullable enable
using System.Drawing;
using System.Windows.Forms;

namespace OoxmlFontCleaner.WinForms
{
    partial class MainForm
    {
        private System.ComponentModel.IContainer? components = null;

        private Panel panelTop = null!;
        private Panel panelDropZone = null!;
        private TableLayoutPanel tblDropZone = null!;
        private TableLayoutPanel tblDropText = null!;
        private FlowLayoutPanel flowDropButtons = null!;
        private Label lblDropTitle = null!;
        private Label lblDropSubtitle = null!;
        private Button btnAddFiles = null!;
        private Button btnClear = null!;

        private ListView lvFonts = null!;
        private ColumnHeader colFontName = null!;
        private ColumnHeader colStyles = null!;
        private ColumnHeader colUsage = null!;
        private ColumnHeader colCompressedSize = null!;
        private ColumnHeader colUncompressedSize = null!;
        private ColumnHeader colPartCount = null!;

        private Panel panelBottom = null!;
        private TableLayoutPanel tblBottom = null!;
        private FlowLayoutPanel flowQuickSelect = null!;
        private FlowLayoutPanel flowOptions = null!;
        private Button btnSelectAll = null!;
        private Button btnSelectUnused = null!;
        private Button btnDeselectAll = null!;
        private CheckBox chkCreateBackup = null!;
        private CheckBox chkPreserveTimestamp = null!;
        private Label lblSummary = null!;
        private Button btnExecute = null!;

        private StatusStrip statusStrip = null!;
        private ToolStripStatusLabel lblStatus = null!;
        private ToolStripProgressBar progressBar = null!;

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                components?.Dispose();
                _dpiFont?.Dispose();
                _dpiFont = null;
            }

            base.Dispose(disposing);
        }

        private void InitializeComponent()
        {
            this.components = new System.ComponentModel.Container();
            this.panelTop = new Panel();
            this.panelDropZone = new Panel();
            this.tblDropZone = new TableLayoutPanel();
            this.tblDropText = new TableLayoutPanel();
            this.flowDropButtons = new FlowLayoutPanel();
            this.lblDropTitle = new Label();
            this.lblDropSubtitle = new Label();
            this.btnAddFiles = new Button();
            this.btnClear = new Button();

            this.lvFonts = new ListView();
            this.colFontName = new ColumnHeader();
            this.colStyles = new ColumnHeader();
            this.colUsage = new ColumnHeader();
            this.colCompressedSize = new ColumnHeader();
            this.colUncompressedSize = new ColumnHeader();
            this.colPartCount = new ColumnHeader();

            this.panelBottom = new Panel();
            this.tblBottom = new TableLayoutPanel();
            this.flowQuickSelect = new FlowLayoutPanel();
            this.flowOptions = new FlowLayoutPanel();
            this.btnSelectAll = new Button();
            this.btnSelectUnused = new Button();
            this.btnDeselectAll = new Button();
            this.chkCreateBackup = new CheckBox();
            this.chkPreserveTimestamp = new CheckBox();
            this.lblSummary = new Label();
            this.btnExecute = new Button();

            this.statusStrip = new StatusStrip();
            this.lblStatus = new ToolStripStatusLabel();
            this.progressBar = new ToolStripProgressBar();

            this.panelTop.SuspendLayout();
            this.panelDropZone.SuspendLayout();
            this.tblDropZone.SuspendLayout();
            this.tblDropText.SuspendLayout();
            this.flowDropButtons.SuspendLayout();
            this.panelBottom.SuspendLayout();
            this.tblBottom.SuspendLayout();
            this.flowQuickSelect.SuspendLayout();
            this.flowOptions.SuspendLayout();
            this.statusStrip.SuspendLayout();
            this.SuspendLayout();

            // Form (OS 標準フォント・標準システムカラーを使用)
            this.AutoScaleDimensions = new SizeF(96F, 96F);
            this.AutoScaleMode = AutoScaleMode.Dpi;
            this.Font = SystemFonts.MessageBoxFont;
            this.ClientSize = new Size(980, 660);
            this.MinimumSize = new Size(640, 440);
            this.Text = "OOXML Font Cleaner";
            this.AllowDrop = true;
            this.StartPosition = FormStartPosition.CenterScreen;
            this.AcceptButton = this.btnExecute;

            // panelTop
            this.panelTop.Dock = DockStyle.Top;
            this.panelTop.AutoSize = true;
            this.panelTop.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            this.panelTop.Padding = new Padding(12, 12, 12, 8);

            // panelDropZone
            this.panelDropZone.Dock = DockStyle.Top;
            this.panelDropZone.AutoSize = true;
            this.panelDropZone.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            this.panelDropZone.BackColor = SystemColors.Window;
            this.panelDropZone.Padding = new Padding(12, 10, 12, 10);
            this.panelDropZone.Paint += PanelDropZone_Paint;

            // tblDropZone (2 columns: text 100%, buttons AutoSize)
            this.tblDropZone.Dock = DockStyle.Fill;
            this.tblDropZone.AutoSize = true;
            this.tblDropZone.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            this.tblDropZone.ColumnCount = 2;
            this.tblDropZone.RowCount = 1;
            this.tblDropZone.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            this.tblDropZone.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            this.tblDropZone.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // tblDropText
            this.tblDropText.Dock = DockStyle.Fill;
            this.tblDropText.AutoSize = true;
            this.tblDropText.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            this.tblDropText.ColumnCount = 1;
            this.tblDropText.RowCount = 2;
            this.tblDropText.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            this.tblDropText.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            this.tblDropText.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // lblDropTitle
            this.lblDropTitle.AutoSize = true;
            this.lblDropTitle.Margin = new Padding(0, 0, 8, 4);
            this.lblDropTitle.Text = "ここに Office 文書 (.docx / .xlsx / .pptx 等) をドラッグ＆ドロップ";

            // lblDropSubtitle
            this.lblDropSubtitle.AutoSize = true;
            this.lblDropSubtitle.ForeColor = SystemColors.GrayText;
            this.lblDropSubtitle.Margin = new Padding(0, 0, 8, 0);
            this.lblDropSubtitle.Text = "複数ファイル・フォルダのまとめてドロップに対応しています。埋め込みフォント一覧とサイズを解析します。";

            this.tblDropText.Controls.Add(this.lblDropTitle, 0, 0);
            this.tblDropText.Controls.Add(this.lblDropSubtitle, 0, 1);

            // flowDropButtons
            this.flowDropButtons.AutoSize = true;
            this.flowDropButtons.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            this.flowDropButtons.Anchor = AnchorStyles.Right;
            this.flowDropButtons.WrapContents = false;
            this.flowDropButtons.Margin = new Padding(8, 0, 0, 0);

            // btnAddFiles
            this.btnAddFiles.AutoSize = true;
            this.btnAddFiles.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            this.btnAddFiles.Padding = new Padding(8, 3, 8, 3);
            this.btnAddFiles.Margin = new Padding(0, 0, 6, 0);
            this.btnAddFiles.Text = "ファイルを追加...";
            this.btnAddFiles.UseVisualStyleBackColor = true;
            this.btnAddFiles.Click += BtnAddFiles_Click;

            // btnClear
            this.btnClear.AutoSize = true;
            this.btnClear.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            this.btnClear.Padding = new Padding(8, 3, 8, 3);
            this.btnClear.Margin = new Padding(0);
            this.btnClear.Text = "リストをクリア";
            this.btnClear.UseVisualStyleBackColor = true;
            this.btnClear.Click += BtnClear_Click;

            this.flowDropButtons.Controls.Add(this.btnAddFiles);
            this.flowDropButtons.Controls.Add(this.btnClear);

            this.tblDropZone.Controls.Add(this.tblDropText, 0, 0);
            this.tblDropZone.Controls.Add(this.flowDropButtons, 1, 0);
            this.panelDropZone.Controls.Add(this.tblDropZone);
            this.panelTop.Controls.Add(this.panelDropZone);

            // lvFonts
            this.lvFonts.Dock = DockStyle.Fill;
            this.lvFonts.View = View.Details;
            this.lvFonts.CheckBoxes = true;
            this.lvFonts.FullRowSelect = true;
            this.lvFonts.GridLines = true;
            this.lvFonts.ShowGroups = true;
            this.lvFonts.HideSelection = false;
            this.lvFonts.Columns.AddRange(new ColumnHeader[]
            {
                this.colFontName,
                this.colStyles,
                this.colUsage,
                this.colCompressedSize,
                this.colUncompressedSize,
                this.colPartCount
            });
            this.lvFonts.ItemCheck += LvFonts_ItemCheck;
            this.lvFonts.ItemChecked += LvFonts_ItemChecked;

            this.colFontName.Text = "フォント名（チェックで削除対象）";
            this.colFontName.Width = 270;

            this.colStyles.Text = "スタイル";
            this.colStyles.Width = 140;

            this.colUsage.Text = "文書内での使用状況";
            this.colUsage.Width = 195;

            this.colCompressedSize.Text = "圧縮サイズ (削減見込み)";
            this.colCompressedSize.Width = 155;
            this.colCompressedSize.TextAlign = HorizontalAlignment.Right;

            this.colUncompressedSize.Text = "展開サイズ";
            this.colUncompressedSize.Width = 110;
            this.colUncompressedSize.TextAlign = HorizontalAlignment.Right;

            this.colPartCount.Text = "パーツ数";
            this.colPartCount.Width = 75;
            this.colPartCount.TextAlign = HorizontalAlignment.Right;

            // panelBottom
            this.panelBottom.Dock = DockStyle.Bottom;
            this.panelBottom.AutoSize = true;
            this.panelBottom.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            this.panelBottom.Padding = new Padding(12, 8, 12, 10);

            this.tblBottom.Dock = DockStyle.Top;
            this.tblBottom.AutoSize = true;
            this.tblBottom.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            this.tblBottom.ColumnCount = 2;
            this.tblBottom.RowCount = 2;
            this.tblBottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            this.tblBottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            this.tblBottom.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            this.tblBottom.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // flowQuickSelect
            this.flowQuickSelect.AutoSize = true;
            this.flowQuickSelect.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            this.flowQuickSelect.WrapContents = false;
            this.flowQuickSelect.Margin = new Padding(0, 0, 12, 6);

            this.btnSelectAll.AutoSize = true;
            this.btnSelectAll.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            this.btnSelectAll.Padding = new Padding(8, 3, 8, 3);
            this.btnSelectAll.Margin = new Padding(0, 0, 6, 0);
            this.btnSelectAll.Text = "すべて選択";
            this.btnSelectAll.UseVisualStyleBackColor = true;
            this.btnSelectAll.Click += BtnSelectAll_Click;

            this.btnSelectUnused.AutoSize = true;
            this.btnSelectUnused.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            this.btnSelectUnused.Padding = new Padding(8, 3, 8, 3);
            this.btnSelectUnused.Margin = new Padding(0, 0, 6, 0);
            this.btnSelectUnused.Text = "削除推奨を選択";
            this.btnSelectUnused.UseVisualStyleBackColor = true;
            this.btnSelectUnused.Click += BtnSelectUnused_Click;

            this.btnDeselectAll.AutoSize = true;
            this.btnDeselectAll.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            this.btnDeselectAll.Padding = new Padding(8, 3, 8, 3);
            this.btnDeselectAll.Margin = new Padding(0);
            this.btnDeselectAll.Text = "選択解除";
            this.btnDeselectAll.UseVisualStyleBackColor = true;
            this.btnDeselectAll.Click += BtnDeselectAll_Click;

            this.flowQuickSelect.Controls.Add(this.btnSelectAll);
            this.flowQuickSelect.Controls.Add(this.btnSelectUnused);
            this.flowQuickSelect.Controls.Add(this.btnDeselectAll);

            // flowOptions
            this.flowOptions.AutoSize = true;
            this.flowOptions.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            this.flowOptions.WrapContents = false;
            this.flowOptions.Anchor = AnchorStyles.Left;
            this.flowOptions.Padding = new Padding(0);
            this.flowOptions.Margin = new Padding(0, 4, 12, 0);

            // chkCreateBackup
            this.chkCreateBackup.AutoSize = true;
            this.chkCreateBackup.Checked = true;
            this.chkCreateBackup.CheckState = CheckState.Checked;
            this.chkCreateBackup.Anchor = AnchorStyles.Left;
            this.chkCreateBackup.Margin = new Padding(2, 0, 14, 0);
            this.chkCreateBackup.Padding = new Padding(0);
            this.chkCreateBackup.Text = "上書き前にバックアップを作成する（ファイル名.bak.拡張子）";

            // chkPreserveTimestamp
            this.chkPreserveTimestamp.AutoSize = true;
            this.chkPreserveTimestamp.Checked = true;
            this.chkPreserveTimestamp.CheckState = CheckState.Checked;
            this.chkPreserveTimestamp.Anchor = AnchorStyles.Left;
            this.chkPreserveTimestamp.Margin = new Padding(0);
            this.chkPreserveTimestamp.Padding = new Padding(0);
            this.chkPreserveTimestamp.Text = "更新日時を引き継ぐ";

            this.flowOptions.Controls.Add(this.chkCreateBackup);
            this.flowOptions.Controls.Add(this.chkPreserveTimestamp);

            // lblSummary
            this.lblSummary.Dock = DockStyle.Fill;
            this.lblSummary.AutoSize = true;
            this.lblSummary.TextAlign = ContentAlignment.MiddleRight;
            this.lblSummary.Margin = new Padding(8, 0, 0, 6);
            this.lblSummary.Text = "ファイルが読み込まれていません";

            // btnExecute (OS 標準ボタンスタイル)
            this.btnExecute.AutoSize = true;
            this.btnExecute.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            this.btnExecute.Anchor = AnchorStyles.Right;
            this.btnExecute.Padding = new Padding(14, 5, 14, 5);
            this.btnExecute.Margin = new Padding(8, 0, 0, 0);
            this.btnExecute.Text = "選択したフォントを削除して上書き保存";
            this.btnExecute.UseVisualStyleBackColor = true;
            this.btnExecute.Enabled = false;
            this.btnExecute.Click += BtnExecute_Click;

            this.tblBottom.Controls.Add(this.flowQuickSelect, 0, 0);
            this.tblBottom.Controls.Add(this.lblSummary, 1, 0);
            this.tblBottom.Controls.Add(this.flowOptions, 0, 1);
            this.tblBottom.Controls.Add(this.btnExecute, 1, 1);
            this.panelBottom.Controls.Add(this.tblBottom);

            // statusStrip
            this.statusStrip.Items.AddRange(new ToolStripItem[]
            {
                this.lblStatus,
                this.progressBar
            });
            this.lblStatus.Spring = true;
            this.lblStatus.TextAlign = ContentAlignment.MiddleLeft;
            this.lblStatus.Text = "準備完了 — Word / Excel / PowerPoint ファイルをドロップしてください";
            this.progressBar.Visible = false;
            this.progressBar.Size = new Size(160, 16);

            // Add controls (order matters for Dock)
            var listContainer = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(12, 0, 12, 0)
            };
            listContainer.Controls.Add(this.lvFonts);

            this.Controls.Add(listContainer);
            this.Controls.Add(this.panelTop);
            this.Controls.Add(this.panelBottom);
            this.Controls.Add(this.statusStrip);

            // Events on Form
            this.DragEnter += MainForm_DragEnter;
            this.DragLeave += MainForm_DragLeave;
            this.DragDrop += MainForm_DragDrop;
            this.Load += MainForm_Load;
            this.Shown += MainForm_Shown;
            this.DpiChanged += MainForm_DpiChanged;

            this.panelTop.ResumeLayout(false);
            this.panelTop.PerformLayout();
            this.panelDropZone.ResumeLayout(false);
            this.panelDropZone.PerformLayout();
            this.tblDropZone.ResumeLayout(false);
            this.tblDropZone.PerformLayout();
            this.tblDropText.ResumeLayout(false);
            this.tblDropText.PerformLayout();
            this.flowDropButtons.ResumeLayout(false);
            this.flowDropButtons.PerformLayout();
            this.panelBottom.ResumeLayout(false);
            this.panelBottom.PerformLayout();
            this.tblBottom.ResumeLayout(false);
            this.tblBottom.PerformLayout();
            this.flowQuickSelect.ResumeLayout(false);
            this.flowQuickSelect.PerformLayout();
            this.flowOptions.ResumeLayout(false);
            this.flowOptions.PerformLayout();
            this.statusStrip.ResumeLayout(false);
            this.statusStrip.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();
        }
    }
}
