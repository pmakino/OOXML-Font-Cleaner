using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using OoxmlFontCleaner.Core.Models;
using OoxmlFontCleaner.Core.Services;

namespace OoxmlFontCleaner.WinForms
{
    public partial class MainForm : Form
    {
        private sealed class FontRowTag
        {
            public FontRowTag(DocumentInspectionResult document, EmbeddedFontInfo? font)
            {
                Document = document;
                Font = font;
            }

            public DocumentInspectionResult Document { get; }
            public EmbeddedFontInfo? Font { get; }
            public bool IsSelectable => Font != null;
        }

        private static readonly int[] BaseColumnWidths = { 270, 140, 195, 155, 110, 75 };

        private readonly OoxmlFontAnalyzer _analyzer = new OoxmlFontAnalyzer();
        private readonly OoxmlFontCleanerService _cleaner = new OoxmlFontCleanerService();
        private readonly List<DocumentInspectionResult> _documents = new List<DocumentInspectionResult>();
        private readonly string[] _initialPaths;

        private bool _isDragging;
        private bool _isBusy;
        private bool _suppressItemCheckEvents;
        private Font? _dpiFont;

        public MainForm(string[]? initialPaths = null)
        {
            _initialPaths = initialPaths ?? Array.Empty<string>();
            InitializeComponent();
            ApplyApplicationIcon();
            UpdateSummaryAndButtons();
        }

        private void ApplyApplicationIcon()
        {
            try
            {
                Icon? appIcon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
                if (appIcon != null)
                {
                    this.Icon = appIcon;
                }
            }
            catch
            {
                // アイコン取得失敗時は既定アイコンを使用
            }
        }

        private const int WM_DPICHANGED = 0x02E0;

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.Escape && !_isBusy)
            {
                this.Close();
                return true;
            }

            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void MainForm_Load(object? sender, EventArgs e)
        {
            ApplyDpiFont(this.DeviceDpi);
            ApplyDpiScaling(this.DeviceDpi);
        }

        private void MainForm_DpiChanged(object? sender, DpiChangedEventArgs e)
        {
            // base.WndProc(WM_DPICHANGED) 完了後にフォントと列幅を確定させる
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_DPICHANGED)
            {
                this.MinimumSize = Size.Empty;
            }

            base.WndProc(ref m);
            if (m.Msg == WM_DPICHANGED)
            {
                int dpi = (int)(m.WParam.ToInt64() & 0xFFFF);
                if (dpi <= 0)
                {
                    dpi = this.DeviceDpi;
                }

                ApplyDpiFont(dpi);
                ApplyDpiScaling(dpi);
            }
        }

        private void ApplyDpiFont(int dpi)
        {
            int effectiveDpi = dpi > 0 ? dpi : 96;
            Font baseFont = SystemFonts.MessageBoxFont;
            float pixelSize = baseFont.SizeInPoints * effectiveDpi / 72.0f;
            var nextFont = new Font(baseFont.FontFamily, pixelSize, baseFont.Style, GraphicsUnit.Pixel);
            Font? oldFont = _dpiFont;
            _dpiFont = nextFont;

            this.SuspendLayout();
            try
            {
                this.Font = nextFont;
                statusStrip.Font = nextFont;
            }
            finally
            {
                this.ResumeLayout(performLayout: true);
            }

            oldFont?.Dispose();
        }

        private void ApplyDpiScaling(int dpi)
        {
            float scale = dpi > 0 ? dpi / 96.0f : 1.0f;
            this.MinimumSize = new Size((int)Math.Round(640 * scale), (int)Math.Round(440 * scale));

            // フォントは WinForms の PerMonitorV2 標準スケーリングに完全に委譲し、
            // 自動スケールされない ListView 列幅とプログレスバー幅のみ調整する
            lvFonts.BeginUpdate();
            try
            {
                for (int i = 0; i < lvFonts.Columns.Count && i < BaseColumnWidths.Length; i++)
                {
                    lvFonts.Columns[i].Width = (int)Math.Round(BaseColumnWidths[i] * scale);
                }
            }
            finally
            {
                lvFonts.EndUpdate();
            }

            progressBar.Size = new Size((int)Math.Round(160 * scale), (int)Math.Round(16 * scale));
            this.PerformLayout();
            panelDropZone.Invalidate();
        }

        private async void MainForm_Shown(object? sender, EventArgs e)
        {
            if (_initialPaths.Length > 0)
            {
                await LoadPathsAsync(_initialPaths, append: false);
            }
        }

        private void PanelDropZone_Paint(object? sender, PaintEventArgs e)
        {
            float scale = this.DeviceDpi > 0 ? this.DeviceDpi / 96.0f : 1.0f;
            float penWidth = (_isDragging ? 2f : 1f) * scale;
            int inset = Math.Max(1, (int)Math.Ceiling(penWidth / 2f));
            var rect = new Rectangle(inset, inset, panelDropZone.Width - inset * 2 - 1, panelDropZone.Height - inset * 2 - 1);
            Color borderColor = _isDragging
                ? SystemColors.Highlight
                : SystemColors.ControlDark;

            using (var pen = new Pen(borderColor, penWidth))
            {
                pen.DashStyle = DashStyle.Dash;
                e.Graphics.DrawRectangle(pen, rect);
            }
        }

        private void MainForm_DragEnter(object? sender, DragEventArgs e)
        {
            if (_isBusy)
            {
                e.Effect = DragDropEffects.None;
                return;
            }

            if (e.Data != null && e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                e.Effect = DragDropEffects.Copy;
                SetDragHighlight(true);
            }
            else
            {
                e.Effect = DragDropEffects.None;
            }
        }

        private void MainForm_DragLeave(object? sender, EventArgs e)
        {
            SetDragHighlight(false);
        }

        private async void MainForm_DragDrop(object? sender, DragEventArgs e)
        {
            SetDragHighlight(false);
            if (_isBusy || e.Data == null || !e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                return;
            }

            if (e.Data.GetData(DataFormats.FileDrop) is string[] droppedPaths && droppedPaths.Length > 0)
            {
                await LoadPathsAsync(droppedPaths, append: true);
            }
        }

        private void SetDragHighlight(bool active)
        {
            if (_isDragging == active)
            {
                return;
            }

            _isDragging = active;
            panelDropZone.BackColor = active
                ? SystemColors.ControlLight
                : SystemColors.Window;
            panelDropZone.Invalidate();
        }

        private async void BtnAddFiles_Click(object? sender, EventArgs e)
        {
            if (_isBusy)
            {
                return;
            }

            using (var dialog = new OpenFileDialog())
            {
                dialog.Title = "OOXML ファイルを選択";
                dialog.Filter = "OOXML 文書 (*.docx;*.docm;*.dotx;*.dotm;*.xlsx;*.xlsm;*.xltx;*.xltm;*.xlam;*.pptx;*.pptm;*.ppsx;*.ppsm;*.potx;*.potm;*.ppam)|*.docx;*.docm;*.dotx;*.dotm;*.xlsx;*.xlsm;*.xltx;*.xltm;*.xlam;*.pptx;*.pptm;*.ppsx;*.ppsm;*.potx;*.potm;*.ppam|Word (*.docx;*.docm;*.dotx;*.dotm)|*.docx;*.docm;*.dotx;*.dotm|Excel (*.xlsx;*.xlsm;*.xltx;*.xltm;*.xlam)|*.xlsx;*.xlsm;*.xltx;*.xltm;*.xlam|PowerPoint (*.pptx;*.pptm;*.ppsx;*.ppsm;*.potx;*.potm;*.ppam)|*.pptx;*.pptm;*.ppsx;*.ppsm;*.potx;*.potm;*.ppam|すべてのファイル (*.*)|*.*";
                dialog.Multiselect = true;

                if (dialog.ShowDialog(this) == DialogResult.OK && dialog.FileNames.Length > 0)
                {
                    await LoadPathsAsync(dialog.FileNames, append: true);
                }
            }
        }

        private void BtnClear_Click(object? sender, EventArgs e)
        {
            if (_isBusy)
            {
                return;
            }

            _documents.Clear();
            RebuildListView();
            lblStatus.Text = "リストをクリアしました";
        }

        private async Task LoadPathsAsync(IEnumerable<string> inputPaths, bool append)
        {
            List<string> resolvedFiles = ExpandSupportedFiles(inputPaths);
            if (resolvedFiles.Count == 0)
            {
                MessageBox.Show(
                    this,
                    "対応している Office 文書 (.docx / .xlsx / .pptx 等) が見つかりませんでした。",
                    "OOXML Font Cleaner",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }

            SetBusy(true, $"解析中... ({resolvedFiles.Count} ファイル)");
            try
            {
                List<DocumentInspectionResult> results = await Task.Run(() =>
                    resolvedFiles.Select(path => _analyzer.Analyze(path)).ToList());

                if (!append)
                {
                    _documents.Clear();
                }

                foreach (DocumentInspectionResult result in results)
                {
                    int existingIndex = _documents.FindIndex(d =>
                        string.Equals(d.FilePath, result.FilePath, StringComparison.OrdinalIgnoreCase));
                    if (existingIndex >= 0)
                    {
                        _documents[existingIndex] = result;
                    }
                    else
                    {
                        _documents.Add(result);
                    }
                }

                RebuildListView();

                int totalFonts = _documents.Sum(d => d.EmbeddedFonts.Count);
                lblStatus.Text = $"解析完了: {_documents.Count} ファイル / 埋め込みフォント計 {totalFonts} 件";
            }
            finally
            {
                SetBusy(false);
            }
        }

        private static List<string> ExpandSupportedFiles(IEnumerable<string> inputPaths)
        {
            var files = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (string rawPath in inputPaths)
            {
                if (string.IsNullOrWhiteSpace(rawPath))
                {
                    continue;
                }

                if (File.Exists(rawPath))
                {
                    if (DocumentFormatHelper.IsSupportedFile(rawPath) && seen.Add(rawPath))
                    {
                        files.Add(rawPath);
                    }
                }
                else if (Directory.Exists(rawPath))
                {
                    try
                    {
                        foreach (string file in Directory.EnumerateFiles(rawPath, "*.*", SearchOption.AllDirectories))
                        {
                            // Office の一時ロックファイル (~$...) やバックアップ (*.bak.*) は除外
                            string name = Path.GetFileName(file);
                            if (name.StartsWith("~$", StringComparison.Ordinal) || IsBackupFileName(name))
                            {
                                continue;
                            }

                            if (DocumentFormatHelper.IsSupportedFile(file) && seen.Add(file))
                            {
                                files.Add(file);
                            }
                        }
                    }
                    catch
                    {
                        // アクセス権限がないフォルダ等はスキップ
                    }
                }
            }

            return files;
        }

        private static bool IsBackupFileName(string fileName)
        {
            string stem = Path.GetFileNameWithoutExtension(fileName);
            int bakIndex = stem.LastIndexOf(".bak", StringComparison.OrdinalIgnoreCase);
            if (bakIndex < 0)
            {
                return false;
            }

            string suffix = stem.Substring(bakIndex + 4);
            if (suffix.Length == 0)
            {
                return true;
            }

            foreach (char ch in suffix)
            {
                if (!char.IsDigit(ch))
                {
                    return false;
                }
            }

            return true;
        }

        private void RebuildListView()
        {
            _suppressItemCheckEvents = true;
            lvFonts.BeginUpdate();
            try
            {
                lvFonts.Items.Clear();
                lvFonts.Groups.Clear();

                foreach (DocumentInspectionResult doc in _documents)
                {
                    string header = doc.HasError
                        ? $"{doc.FileName} — エラー"
                        : $"{doc.FileName} — {ByteSizeFormatter.Format(doc.OriginalFileSize)}（埋め込みフォント {doc.EmbeddedFonts.Count} 件 / 合計 {ByteSizeFormatter.Format(doc.TotalEmbeddedCompressedSize)}）";

                    var group = new ListViewGroup(header, HorizontalAlignment.Left);
                    lvFonts.Groups.Add(group);

                    if (doc.HasError)
                    {
                        var errItem = new ListViewItem($"[エラー] {doc.ErrorMessage}", group)
                        {
                            Tag = new FontRowTag(doc, null)
                        };
                        lvFonts.Items.Add(errItem);
                        continue;
                    }

                    if (doc.EmbeddedFonts.Count == 0)
                    {
                        var emptyItem = new ListViewItem("（埋め込みフォントはありません）", group)
                        {
                            ForeColor = SystemColors.GrayText,
                            Tag = new FontRowTag(doc, null)
                        };
                        lvFonts.Items.Add(emptyItem);
                        continue;
                    }

                    foreach (EmbeddedFontInfo font in doc.EmbeddedFonts)
                    {
                        var item = new ListViewItem(font.FontName, group)
                        {
                            Tag = new FontRowTag(doc, font),
                            Checked = font.IsRecommendedForRemoval
                        };

                        item.SubItems.Add(font.StylesSummary);
                        item.SubItems.Add(FormatUsageStatus(font));
                        item.SubItems.Add(ByteSizeFormatter.Format(font.TotalCompressedSize));
                        item.SubItems.Add(ByteSizeFormatter.Format(font.TotalUncompressedSize));
                        item.SubItems.Add(font.Parts.Count.ToString());

                        lvFonts.Items.Add(item);
                    }
                }
            }
            finally
            {
                lvFonts.EndUpdate();
                _suppressItemCheckEvents = false;
            }

            UpdateSummaryAndButtons();
        }

        private void LvFonts_ItemCheck(object? sender, ItemCheckEventArgs e)
        {
            if (_suppressItemCheckEvents)
            {
                return;
            }

            // エラー行・埋め込みフォントなし行はチェック不可にする
            if (e.Index >= 0 && e.Index < lvFonts.Items.Count)
            {
                if (lvFonts.Items[e.Index].Tag is FontRowTag tag && !tag.IsSelectable)
                {
                    e.NewValue = CheckState.Unchecked;
                }
            }
        }

        private void LvFonts_ItemChecked(object? sender, ItemCheckedEventArgs e)
        {
            if (_suppressItemCheckEvents)
            {
                return;
            }

            UpdateSummaryAndButtons();
        }

        private void BtnSelectAll_Click(object? sender, EventArgs e)
        {
            SetCheckStateByPredicate(_ => true);
        }

        private void BtnSelectUnused_Click(object? sender, EventArgs e)
        {
            SetCheckStateByPredicate(font => font.IsRecommendedForRemoval);
        }

        private void BtnDeselectAll_Click(object? sender, EventArgs e)
        {
            SetCheckStateByPredicate(_ => false);
        }

        private void SetCheckStateByPredicate(Func<EmbeddedFontInfo, bool> predicate)
        {
            if (_isBusy)
            {
                return;
            }

            _suppressItemCheckEvents = true;
            lvFonts.BeginUpdate();
            try
            {
                foreach (ListViewItem item in lvFonts.Items)
                {
                    if (item.Tag is FontRowTag tag && tag.Font != null)
                    {
                        item.Checked = predicate(tag.Font);
                    }
                }
            }
            finally
            {
                lvFonts.EndUpdate();
                _suppressItemCheckEvents = false;
            }

            UpdateSummaryAndButtons();
        }

        private void UpdateSummaryAndButtons()
        {
            int selectedFontCount = 0;
            long estimatedSavedBytes = 0;
            var targetDocs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (ListViewItem item in lvFonts.Items)
            {
                if (item.Checked && item.Tag is FontRowTag tag && tag.Font != null)
                {
                    selectedFontCount++;
                    estimatedSavedBytes += tag.Font.TotalCompressedSize;
                    targetDocs.Add(tag.Document.FilePath);
                }
            }

            bool hasSelectableFonts = _documents.Any(d => d.EmbeddedFonts.Count > 0);
            btnSelectAll.Enabled = !_isBusy && hasSelectableFonts;
            btnSelectUnused.Enabled = !_isBusy && hasSelectableFonts;
            btnDeselectAll.Enabled = !_isBusy && hasSelectableFonts;
            btnClear.Enabled = !_isBusy && _documents.Count > 0;
            btnAddFiles.Enabled = !_isBusy;
            chkCreateBackup.Enabled = !_isBusy;
            chkPreserveTimestamp.Enabled = !_isBusy;
            btnExecute.Enabled = !_isBusy && selectedFontCount > 0;

            if (_documents.Count == 0)
            {
                lblSummary.Text = "ファイルが読み込まれていません";
            }
            else if (selectedFontCount == 0)
            {
                long totalSize = _documents.Sum(d => d.OriginalFileSize);
                lblSummary.Text = $"削除対象が選択されていません（読込計: {ByteSizeFormatter.Format(totalSize)}）";
            }
            else
            {
                lblSummary.Text = $"選択中: {selectedFontCount} 件（{targetDocs.Count} ファイル） / 削減見込み: 約 {ByteSizeFormatter.Format(estimatedSavedBytes)}";
            }
        }

        private async void BtnExecute_Click(object? sender, EventArgs e)
        {
            if (_isBusy)
            {
                return;
            }

            // ファイルごとに削除対象フォントIDを収集
            var plan = new Dictionary<DocumentInspectionResult, HashSet<string>>();
            foreach (ListViewItem item in lvFonts.Items)
            {
                if (item.Checked && item.Tag is FontRowTag tag && tag.Font != null)
                {
                    if (!plan.TryGetValue(tag.Document, out HashSet<string>? ids))
                    {
                        ids = new HashSet<string>(StringComparer.Ordinal);
                        plan[tag.Document] = ids;
                    }

                    ids.Add(tag.Font.Id);
                }
            }

            if (plan.Count == 0)
            {
                return;
            }

            bool createBackup = chkCreateBackup.Checked;
            bool preserveTimestamp = chkPreserveTimestamp.Checked;
            int totalSelectedFonts = plan.Values.Sum(s => s.Count);
            string backupNote = createBackup
                ? "※ 上書き前に元ファイルと同じフォルダへバックアップ（ファイル名.bak.拡張子）を作成します。"
                : "※ バックアップは作成されません（元ファイルが直接上書きされます）。";

            DialogResult confirm = MessageBox.Show(
                this,
                $"{plan.Count} ファイルから計 {totalSelectedFonts} 件の埋め込みフォントを削除して上書き保存します。\n\n{backupNote}\n\n実行してよろしいですか？",
                "削除の確認",
                MessageBoxButtons.YesNo,
                createBackup ? MessageBoxIcon.Question : MessageBoxIcon.Warning,
                MessageBoxDefaultButton.Button1);

            if (confirm != DialogResult.Yes)
            {
                return;
            }

            SetBusy(true, $"フォントを削除中... ({plan.Count} ファイル)");
            try
            {
                List<CleanResult> results = await Task.Run(() =>
                {
                    var list = new List<CleanResult>();
                    foreach (KeyValuePair<DocumentInspectionResult, HashSet<string>> kvp in plan)
                    {
                        list.Add(_cleaner.Clean(kvp.Key, kvp.Value, createBackup, preserveTimestamp));
                    }

                    return list;
                });

                // 処理後のファイルを再解析して一覧を最新化
                List<string> allPaths = _documents.Select(d => d.FilePath).ToList();
                List<DocumentInspectionResult> refreshed = await Task.Run(() =>
                    allPaths.Select(p => _analyzer.Analyze(p)).ToList());

                _documents.Clear();
                _documents.AddRange(refreshed);
                RebuildListView();

                ShowCleanResultsDialog(results);
            }
            finally
            {
                SetBusy(false);
            }
        }

        private void ShowCleanResultsDialog(List<CleanResult> results)
        {
            int succeededCount = results.Count(r => r.Succeeded);
            int failedCount = results.Count - succeededCount;
            long totalBefore = results.Where(r => r.Succeeded).Sum(r => r.OriginalFileSize);
            long totalAfter = results.Where(r => r.Succeeded).Sum(r => r.NewFileSize);
            long totalSaved = totalBefore - totalAfter;
            double totalPercent = totalBefore > 0 ? (double)totalSaved / totalBefore * 100.0 : 0.0;

            var sb = new StringBuilder();
            if (succeededCount > 0)
            {
                sb.AppendLine($"成功: {succeededCount} ファイル");
                sb.AppendLine($"合計サイズ: {ByteSizeFormatter.Format(totalBefore)} → {ByteSizeFormatter.Format(totalAfter)}（-{ByteSizeFormatter.Format(totalSaved)} / {totalPercent:0.0}% 削減）");
                sb.AppendLine();
            }

            foreach (CleanResult r in results)
            {
                if (r.Succeeded)
                {
                    sb.AppendLine($"・{r.FileName}: {ByteSizeFormatter.Format(r.OriginalFileSize)} → {ByteSizeFormatter.Format(r.NewFileSize)}（{r.RemovedFontCount} 件削除）");
                    if (!string.IsNullOrEmpty(r.BackupFilePath))
                    {
                        sb.AppendLine($"    バックアップ: {Path.GetFileName(r.BackupFilePath)}");
                    }
                }
                else
                {
                    sb.AppendLine($"・[失敗] {r.FileName}: {r.ErrorMessage}");
                }
            }

            lblStatus.Text = failedCount == 0
                ? $"完了: {succeededCount} ファイル処理（{ByteSizeFormatter.Format(totalBefore)} → {ByteSizeFormatter.Format(totalAfter)} / {totalPercent:0.0}% 削減）"
                : $"完了（一部エラー）: 成功 {succeededCount} 件 / 失敗 {failedCount} 件";

            MessageBox.Show(
                this,
                sb.ToString().TrimEnd(),
                failedCount == 0 ? "処理完了" : "処理結果（一部エラー）",
                MessageBoxButtons.OK,
                failedCount == 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
        }

        private void SetBusy(bool busy, string? statusText = null)
        {
            _isBusy = busy;
            UseWaitCursor = busy;
            progressBar.Visible = busy;
            progressBar.Style = busy ? ProgressBarStyle.Marquee : ProgressBarStyle.Blocks;
            lvFonts.Enabled = !busy;

            if (!string.IsNullOrEmpty(statusText))
            {
                lblStatus.Text = statusText;
            }

            UpdateSummaryAndButtons();
        }

        private static string FormatUsageStatus(EmbeddedFontInfo font)
        {
            switch (font.UsageStatus)
            {
                case FontUsageStatus.Used:
                    return font.IsWindowsOrOfficeBundled
                        ? "使用中（Win/Office標準）"
                        : "使用中";
                case FontUsageStatus.ThemeOrMasterOnly:
                    return "定義のみ（本文未使用）";
                case FontUsageStatus.Unused:
                    return "未使用";
                case FontUsageStatus.Orphaned:
                    return "孤立ファイル";
                default:
                    return font.UsageStatus.ToString();
            }
        }
    }
}
