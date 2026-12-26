using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace DocPageManager;

internal static class Program
{
    [STAThread]
    private static void Main(string[] args)
    {
        if (args.Contains("--self-test", StringComparer.OrdinalIgnoreCase))
        {
            Environment.ExitCode = SelfTests.Run();
            return;
        }

        ApplicationConfiguration.Initialize();
        Application.Run(new MainForm());
    }
}

internal sealed class DocumentItem
{
    public int Order { get; set; }
    public string Path { get; set; } = "";
    public string FileName => System.IO.Path.GetFileName(Path);
    public int PageCount { get; set; }
    public string Pages { get; set; } = "";
    public string Status { get; set; } = "待设置页码";
}

internal sealed class MainForm : Form
{
    private readonly BindingList<DocumentItem> _items = new();
    private readonly DataGridView _grid = new();
    private readonly Label _status = new();
    private readonly ProgressBar _progress = new();
    private readonly TextBox _log = new();
    private readonly Button _mergeButton = new();
    private readonly Button _deleteButton = new();
    private readonly Button _addButton = new();
    private readonly Button _removeButton = new();
    private readonly Button _clearButton = new();
    private readonly Button _moveUpButton = new();
    private readonly Button _moveDownButton = new();
    private int _dragRowIndex = -1;
    private Point _dragStartPoint;

    public MainForm()
    {
        Text = "文档页管家 1.0.0 | Word 页面整理工具";
        MinimumSize = new Size(920, 640);
        Size = new Size(1120, 760);
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("Microsoft YaHei UI", 9F);
        BackColor = Color.FromArgb(245, 247, 250);
        AllowDrop = true;
        DragEnter += HandleDragEnter;
        DragDrop += HandleDragDrop;
        BuildUi();
        RefreshButtons();
    }

    private void BuildUi()
    {
        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 5, Padding = new Padding(18) };
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 72));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 52));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 126));
        Controls.Add(root);

        var header = new Panel { Dock = DockStyle.Fill };
        var title = new Label { Text = "文档页管家", Font = new Font("Microsoft YaHei UI", 20F, FontStyle.Bold), ForeColor = Color.FromArgb(32, 48, 68), AutoSize = true, Location = new Point(0, 2) };
        var subtitle = new Label { Text = "调整文件顺序，逐份选择页面，再合并为可编辑 Word 或另存删除页面后的副本", Font = new Font("Microsoft YaHei UI", 9.5F), ForeColor = Color.FromArgb(103, 116, 132), AutoSize = true, Location = new Point(2, 42) };
        header.Controls.Add(title); header.Controls.Add(subtitle);
        root.Controls.Add(header, 0, 0);

        var toolbar = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.LeftToRight, WrapContents = false, Padding = new Padding(0, 4, 0, 0) };
        _addButton.Text = "添加 Word 文件"; StyleButton(_addButton, true, 142); _addButton.Click += async (_, _) => await AddFilesFromDialog();
        _removeButton.Text = "移除选中项"; StyleButton(_removeButton, false, 118); _removeButton.Click += (_, _) => RemoveSelected();
        _clearButton.Text = "清空列表"; StyleButton(_clearButton, false, 88); _clearButton.Click += (_, _) => { _items.Clear(); RefreshButtons(); UpdateOrderNumbers(); };
        _moveUpButton.Text = "上移"; StyleButton(_moveUpButton, false, 72); _moveUpButton.Click += (_, _) => MoveSelected(-1);
        _moveDownButton.Text = "下移"; StyleButton(_moveDownButton, false, 72); _moveDownButton.Click += (_, _) => MoveSelected(1);
        toolbar.Controls.AddRange(new Control[] { _addButton, _removeButton, _clearButton, _moveUpButton, _moveDownButton });
        root.Controls.Add(toolbar, 0, 1);

        _grid.Dock = DockStyle.Fill;
        _grid.AutoGenerateColumns = false;
        _grid.AllowUserToAddRows = false;
        _grid.AllowUserToDeleteRows = false;
        _grid.AllowDrop = true;
        _grid.RowHeadersVisible = false;
        _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        _grid.MultiSelect = true;
        _grid.BackgroundColor = Color.White;
        _grid.BorderStyle = BorderStyle.FixedSingle;
        _grid.GridColor = Color.FromArgb(230, 234, 239);
        _grid.EnableHeadersVisualStyles = false;
        _grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(238, 242, 247);
        _grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(58, 72, 90);
        _grid.ColumnHeadersDefaultCellStyle.Font = new Font(Font, FontStyle.Bold);
        _grid.ColumnHeadersHeight = 38;
        _grid.RowTemplate.Height = 36;
        _grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(224, 237, 250);
        _grid.DefaultCellStyle.SelectionForeColor = Color.FromArgb(35, 54, 75);
        _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "顺序", DataPropertyName = nameof(DocumentItem.Order), ReadOnly = true, Width = 58 });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Word 文件", DataPropertyName = nameof(DocumentItem.FileName), ReadOnly = true, AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, FillWeight = 42 });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "总页数", DataPropertyName = nameof(DocumentItem.PageCount), ReadOnly = true, Width = 72 });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "要处理的页码", DataPropertyName = nameof(DocumentItem.Pages), Width = 205, ToolTipText = "示例：2-5,8,11-13；也可以点击右侧“选择页面”逐页勾选；留空表示不处理该文件" });
        _grid.Columns.Add(new DataGridViewButtonColumn { Name = "SelectPages", HeaderText = "页面选择", Text = "选择页面…", UseColumnTextForButtonValue = true, Width = 104, SortMode = DataGridViewColumnSortMode.NotSortable });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "状态", DataPropertyName = nameof(DocumentItem.Status), ReadOnly = true, Width = 128 });
        _grid.DataSource = _items;
        _grid.CellEndEdit += (_, e) => ValidateGridRow(e.RowIndex);
        _grid.CellContentClick += GridCellContentClick;
        _grid.MouseDown += GridMouseDown;
        _grid.MouseMove += GridMouseMove;
        _grid.DragEnter += GridDragEnter;
        _grid.DragOver += GridDragOver;
        _grid.DragDrop += GridDragDrop;
        root.Controls.Add(_grid, 0, 2);

        var actionBar = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1, Padding = new Padding(0, 5, 0, 0) };
        actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 218));
        actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 218));
        _status.Text = "可将多个 Word 文件拖入窗口；每个文件分别填写页码范围。";
        _status.ForeColor = Color.FromArgb(91, 106, 123); _status.Dock = DockStyle.Fill; _status.TextAlign = ContentAlignment.MiddleLeft;
        _mergeButton.Text = "合并所选页面为新 Word"; StyleButton(_mergeButton, true, 210); _mergeButton.Dock = DockStyle.Fill; _mergeButton.Click += async (_, _) => await MergeSelectedPages();
        _deleteButton.Text = "删除所选页面（另存副本）"; StyleButton(_deleteButton, false, 210); _deleteButton.Dock = DockStyle.Fill; _deleteButton.Click += async (_, _) => await DeleteSelectedPages();
        actionBar.Controls.Add(_status, 0, 0); actionBar.Controls.Add(_mergeButton, 1, 0); actionBar.Controls.Add(_deleteButton, 2, 0);
        root.Controls.Add(actionBar, 0, 3);

        var logPanel = new Panel { Dock = DockStyle.Fill };
        var logTitle = new Label { Text = "处理记录", Dock = DockStyle.Top, Height = 22, ForeColor = Color.FromArgb(75, 91, 108), Font = new Font(Font, FontStyle.Bold) };
        _log.Dock = DockStyle.Fill; _log.Multiline = true; _log.ReadOnly = true; _log.ScrollBars = ScrollBars.Vertical; _log.BackColor = Color.White; _log.BorderStyle = BorderStyle.FixedSingle; _log.Font = new Font("Consolas", 9F);
        _progress.Dock = DockStyle.Bottom; _progress.Height = 8; _progress.Visible = false;
        logPanel.Controls.Add(_log); logPanel.Controls.Add(_progress); logPanel.Controls.Add(logTitle);
        root.Controls.Add(logPanel, 0, 4);
        AppendLog("欢迎使用文档页管家。可用“上移/下移”调整文件先后顺序；每份文件可在“选择页面”中逐页勾选，或直接输入 2-5,8,11-13。");
    }

    private static void StyleButton(Button button, bool primary, int width)
    {
        button.Width = width; button.Height = 36; button.FlatStyle = FlatStyle.Flat; button.FlatAppearance.BorderSize = primary ? 0 : 1;
        button.FlatAppearance.BorderColor = Color.FromArgb(205, 215, 226);
        button.BackColor = primary ? Color.FromArgb(40, 104, 170) : Color.White;
        button.ForeColor = primary ? Color.White : Color.FromArgb(57, 75, 95);
        button.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold);
        button.Margin = new Padding(0, 0, 10, 0);
        button.Cursor = Cursors.Hand;
    }

    private void HandleDragEnter(object? sender, DragEventArgs e)
    {
        if (e.Data?.GetDataPresent(DataFormats.FileDrop) == true) e.Effect = DragDropEffects.Copy;
    }

    private async void HandleDragDrop(object? sender, DragEventArgs e)
    {
        if (e.Data?.GetData(DataFormats.FileDrop) is string[] paths) await AddFiles(paths);
    }

    private async Task AddFilesFromDialog()
    {
        using var dialog = new OpenFileDialog { Filter = "Word 文档 (*.docx;*.doc;*.docm)|*.docx;*.doc;*.docm", Multiselect = true, Title = "选择一个或多个 Word 文件" };
        if (dialog.ShowDialog(this) == DialogResult.OK) await AddFiles(dialog.FileNames);
    }

    private async Task AddFiles(IEnumerable<string> paths)
    {
        var valid = paths.Where(IsSupportedWordFile).Select(System.IO.Path.GetFullPath).Distinct(StringComparer.OrdinalIgnoreCase)
            .Where(p => !_items.Any(x => string.Equals(x.Path, p, StringComparison.OrdinalIgnoreCase))).ToList();
        if (valid.Count == 0) return;
        SetBusy(true, "正在读取 Word 页数…");
        try
        {
            var results = await WordAutomation.RunStaAsync(() => WordAutomation.ReadPageCounts(valid));
            foreach (var item in results)
            {
                item.Order = _items.Count + 1;
                _items.Add(item);
            }
            UpdateOrderNumbers();
            foreach (var pair in results) AppendLog($"已添加：{pair.FileName}（{pair.PageCount} 页）");
            if (results.Any(x => x.PageCount <= 0)) MessageBox.Show(this, "部分文件无法读取页数。请确认文件未损坏，且电脑已安装桌面版 Microsoft Word。", "读取提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        catch (Exception ex) { ShowError("读取 Word 文件失败", ex); }
        finally { SetBusy(false, "已完成文件读取。请设置每个文件的页码范围。"); RefreshButtons(); }
    }

    private static bool IsSupportedWordFile(string path)
    {
        var ext = System.IO.Path.GetExtension(path).ToLowerInvariant();
        return ext is ".docx" or ".doc" or ".docm";
    }

    private void RemoveSelected()
    {
        var selected = _grid.SelectedRows.Cast<DataGridViewRow>().Select(r => r.DataBoundItem as DocumentItem).Where(x => x != null).Cast<DocumentItem>().ToList();
        foreach (var item in selected) _items.Remove(item);
        UpdateOrderNumbers();
        RefreshButtons();
    }

    private void MoveSelected(int direction)
    {
        if (_grid.CurrentRow?.DataBoundItem is not DocumentItem item) return;
        int oldIndex = _items.IndexOf(item);
        int newIndex = oldIndex + direction;
        if (oldIndex < 0 || newIndex < 0 || newIndex >= _items.Count) return;
        MoveItem(oldIndex, newIndex);
    }

    private void MoveItem(int oldIndex, int newIndex)
    {
        if (oldIndex < 0 || oldIndex >= _items.Count || newIndex < 0 || newIndex >= _items.Count || oldIndex == newIndex) return;
        var item = _items[oldIndex];
        DocumentOrder.Move(_items, oldIndex, newIndex);
        UpdateOrderNumbers();
        if (newIndex < _grid.Rows.Count)
        {
            _grid.ClearSelection();
            _grid.Rows[newIndex].Selected = true;
            _grid.CurrentCell = _grid.Rows[newIndex].Cells[1];
        }
        RefreshButtons();
        AppendLog($"已调整合并顺序：{item.FileName} → 第 {newIndex + 1} 位");
    }

    private void UpdateOrderNumbers()
    {
        for (int i = 0; i < _items.Count; i++) _items[i].Order = i + 1;
        _items.ResetBindings();
        _grid.Refresh();
    }

    private void GridCellContentClick(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0 || e.ColumnIndex < 0 || _grid.Columns[e.ColumnIndex].Name != "SelectPages") return;
        var item = _items[e.RowIndex];
        try
        {
            if (item.PageCount <= 0) throw new InvalidOperationException("该文件尚未成功读取页数，无法逐页选择。请重新添加文件。");
            using var dialog = new PageSelectionDialog(item.PageCount, item.Pages);
            if (dialog.ShowDialog(this) == DialogResult.OK)
            {
                item.Pages = dialog.SelectedExpression;
                ValidateGridRow(e.RowIndex);
                AppendLog($"{item.FileName}：已选择页面 {item.Pages}");
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "页面选择", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private void GridMouseDown(object? sender, MouseEventArgs e)
    {
        var hit = _grid.HitTest(e.X, e.Y);
        _dragRowIndex = hit.RowIndex;
        _dragStartPoint = e.Location;
    }

    private void GridMouseMove(object? sender, MouseEventArgs e)
    {
        if (e.Button != MouseButtons.Left || _dragRowIndex < 0 || _dragRowIndex >= _items.Count) return;
        var dragRect = new Rectangle(_dragStartPoint, System.Drawing.Size.Empty);
        dragRect.Inflate(SystemInformation.DragSize.Width / 2, SystemInformation.DragSize.Height / 2);
        if (dragRect.Contains(e.Location)) return;
        if (_grid.CurrentRow?.DataBoundItem is DocumentItem current && _items.IndexOf(current) == _dragRowIndex)
            _grid.DoDragDrop(current, DragDropEffects.Move);
        _dragRowIndex = -1;
    }

    private void GridDragEnter(object? sender, DragEventArgs e)
    {
        if (e.Data?.GetDataPresent(typeof(DocumentItem)) == true) e.Effect = DragDropEffects.Move;
        else if (e.Data?.GetDataPresent(DataFormats.FileDrop) == true) e.Effect = DragDropEffects.Copy;
    }

    private void GridDragOver(object? sender, DragEventArgs e)
    {
        if (e.Data?.GetDataPresent(typeof(DocumentItem)) == true) e.Effect = DragDropEffects.Move;
    }

    private void GridDragDrop(object? sender, DragEventArgs e)
    {
        if (e.Data?.GetData(typeof(DocumentItem)) is DocumentItem dragged)
        {
            var client = _grid.PointToClient(new Point(e.X, e.Y));
            int targetIndex = _grid.HitTest(client.X, client.Y).RowIndex;
            if (targetIndex < 0) targetIndex = _items.Count - 1;
            MoveItem(_items.IndexOf(dragged), Math.Clamp(targetIndex, 0, _items.Count - 1));
            return;
        }
        if (e.Data?.GetData(DataFormats.FileDrop) is string[] paths) _ = AddFiles(paths);
    }

    private void ValidateGridRow(int rowIndex)
    {
        if (rowIndex < 0 || rowIndex >= _items.Count) return;
        var item = _items[rowIndex];
        try
        {
            if (string.IsNullOrWhiteSpace(item.Pages)) item.Status = "未选择";
            else
            {
                var pages = PageSelection.Parse(item.Pages, item.PageCount);
                item.Status = $"已选择 {pages.Count} 页";
            }
        }
        catch (Exception ex) { item.Status = "页码有误"; _status.Text = ex.Message; }
        _items.ResetBindings();
        _grid.Refresh();
    }

    private List<(DocumentItem Item, List<int> Pages)> GetSelections()
    {
        _grid.EndEdit();
        var selected = new List<(DocumentItem, List<int>)>();
        foreach (var item in _items)
        {
            if (string.IsNullOrWhiteSpace(item.Pages)) continue;
            var pages = PageSelection.Parse(item.Pages, item.PageCount);
            selected.Add((item, pages));
        }
        if (selected.Count == 0) throw new InvalidOperationException("请至少为一个文件填写要处理的页码，例如 2-5,8。");
        return selected;
    }

    private async Task MergeSelectedPages()
    {
        List<(DocumentItem Item, List<int> Pages)> selections;
        try { selections = GetSelections(); }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, "页码设置", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }

        using var save = new SaveFileDialog { Filter = "Word 文档 (*.docx)|*.docx", FileName = "合并后的页面.docx", Title = "保存合并后的 Word 文件" };
        if (save.ShowDialog(this) != DialogResult.OK) return;
        if (selections.Any(s => string.Equals(System.IO.Path.GetFullPath(s.Item.Path), System.IO.Path.GetFullPath(save.FileName), StringComparison.OrdinalIgnoreCase)))
        { MessageBox.Show(this, "输出文件不能覆盖输入文件。请另选保存位置。", "保存位置", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }

        var total = selections.Sum(s => s.Pages.Count);
        var sequence = string.Join(Environment.NewLine, selections.Select((s, i) => $"{i + 1}. {s.Item.FileName}：第 {PageSelection.Compress(s.Pages)} 页"));
        var confirm = MessageBox.Show(this,
            $"将严格按照当前列表顺序合并 {selections.Count} 个文件中的 {total} 个页面：\n\n{sequence}\n\n输出：{save.FileName}\n\n每份来源文件按所选页码依次加入，并为来源页面建立独立分节，尽量保留其页面设置、页眉页脚和文字格式。不同 Word 版本、缺失字体及复杂浮动对象仍可能影响分页，请核对输出文件。\n\n是否继续？",
            "确认合并", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
        if (confirm != DialogResult.Yes) return;

        SetBusy(true, "正在合并页面…");
        _progress.Visible = true; _progress.Value = 0; _progress.Maximum = total;
        try
        {
            IProgress<int> progress = new Progress<int>(v => _progress.Value = Math.Clamp(v, 0, total));
            await WordAutomation.RunStaAsync(() => WordAutomation.MergePages(selections, save.FileName, v => progress.Report(v)));
            AppendLog($"合并完成：{save.FileName}");
            var open = MessageBox.Show(this, "合并完成。是否立即打开新文档？", "处理完成", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
            if (open == DialogResult.Yes) Process.Start(new ProcessStartInfo(save.FileName) { UseShellExecute = true });
        }
        catch (Exception ex) { ShowError("合并页面失败", ex); }
        finally { _progress.Visible = false; SetBusy(false, "合并操作结束。"); }
    }

    private async Task DeleteSelectedPages()
    {
        List<(DocumentItem Item, List<int> Pages)> selections;
        try { selections = GetSelections(); }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, "页码设置", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }

        using var folder = new FolderBrowserDialog { Description = "请选择保存删除页面后文档副本的文件夹", UseDescriptionForTitle = true };
        if (folder.ShowDialog(this) != DialogResult.OK) return;
        var total = selections.Sum(s => s.Pages.Count);
        var confirm = MessageBox.Show(this,
            $"将处理 {selections.Count} 个文件，共删除 {total} 个指定页面。\n\n原文件不会被覆盖；处理结果将保存到：\n{folder.SelectedPath}\n\n注意：删除页面会移除对应页面中的内容，后续内容可能因 Word 自动分页而前移；剩余内容的格式属性会尽量保留，但页码和分页位置可能变化。\n\n是否继续？",
            "确认删除页面", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
        if (confirm != DialogResult.Yes) return;

        SetBusy(true, "正在删除指定页面并保存副本…");
        _progress.Visible = true; _progress.Value = 0; _progress.Maximum = selections.Count;
        try
        {
            IProgress<int> progress = new Progress<int>(v => _progress.Value = Math.Clamp(v, 0, selections.Count));
            var outputs = await WordAutomation.RunStaAsync(() => WordAutomation.DeletePagesToCopies(selections, folder.SelectedPath, v => progress.Report(v)));
            foreach (var output in outputs) AppendLog($"已生成副本：{output}");
            MessageBox.Show(this, $"处理完成，已生成 {outputs.Count} 个文件副本。\n原始文件未被修改。", "处理完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex) { ShowError("删除页面失败", ex); }
        finally { _progress.Visible = false; SetBusy(false, "删除操作结束；原文件保持不变。"); }
    }

    private void SetBusy(bool busy, string message)
    {
        _addButton.Enabled = !busy; _removeButton.Enabled = !busy; _clearButton.Enabled = !busy;
        _moveUpButton.Enabled = !busy; _moveDownButton.Enabled = !busy;
        _mergeButton.Enabled = !busy; _deleteButton.Enabled = !busy; _grid.Enabled = !busy;
        _status.Text = message; Cursor = busy ? Cursors.WaitCursor : Cursors.Default;
    }

    private void RefreshButtons()
    {
        var hasRows = _items.Count > 0;
        _removeButton.Enabled = hasRows; _clearButton.Enabled = hasRows;
        _moveUpButton.Enabled = hasRows; _moveDownButton.Enabled = hasRows;
        _mergeButton.Enabled = hasRows; _deleteButton.Enabled = hasRows;
    }

    private void AppendLog(string message)
    {
        _log.AppendText($"[{DateTime.Now:HH:mm:ss}] {message}{Environment.NewLine}");
    }

    private void ShowError(string title, Exception ex)
    {
        var message = ex is AggregateException ae ? ae.Flatten().InnerExceptions.FirstOrDefault()?.Message ?? ae.Message : ex.Message;
        AppendLog($"错误：{message}");
        MessageBox.Show(this, message + "\n\n请确认已安装桌面版 Microsoft Word，并且文件未被其他程序独占。", title, MessageBoxButtons.OK, MessageBoxIcon.Error);
    }
}

internal static class PageSelection
{
    public static List<int> Parse(string input, int pageCount)
    {
        if (pageCount <= 0) throw new InvalidOperationException("该文件的页数尚未成功读取。");
        var result = new SortedSet<int>();
        foreach (var tokenRaw in input.Split(new[] { ',', '，', ';', '；', '、' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var token = tokenRaw.Trim();
            var match = Regex.Match(token, @"^(\d+)\s*(?:-|~|至|到)\s*(\d+)$");
            if (match.Success)
            {
                int first = int.Parse(match.Groups[1].Value), last = int.Parse(match.Groups[2].Value);
                if (first > last) throw new FormatException($"页码范围“{token}”的起始页大于结束页。");
                CheckBounds(first, last, pageCount, token);
                for (int i = first; i <= last; i++) result.Add(i);
            }
            else if (int.TryParse(token, out var page))
            {
                CheckBounds(page, page, pageCount, token); result.Add(page);
            }
            else throw new FormatException($"无法识别页码“{token}”。请使用 2-5,8,11-13 这样的格式。");
        }
        if (result.Count == 0) throw new FormatException("没有识别到有效页码。");
        return result.ToList();
    }

    public static string Compress(IEnumerable<int> pages)
    {
        var ordered = pages.Distinct().OrderBy(x => x).ToList();
        if (ordered.Count == 0) return "";
        var ranges = new List<string>();
        int start = ordered[0], end = ordered[0];
        for (int i = 1; i < ordered.Count; i++)
        {
            if (ordered[i] == end + 1) { end = ordered[i]; continue; }
            ranges.Add(start == end ? start.ToString() : $"{start}-{end}");
            start = end = ordered[i];
        }
        ranges.Add(start == end ? start.ToString() : $"{start}-{end}");
        return string.Join(",", ranges);
    }

    private static void CheckBounds(int first, int last, int count, string token)
    {
        if (first < 1 || last > count) throw new FormatException($"页码范围“{token}”超出该文件的页数（1-{count}）。");
    }
}

internal sealed class PageSelectionDialog : Form
{
    private readonly CheckedListBox _pages = new();
    private readonly TextBox _rangeInput = new();
    private readonly Label _countLabel = new();
    public string SelectedExpression { get; private set; } = "";

    public PageSelectionDialog(int pageCount, string existingExpression)
    {
        Text = "选择要处理的页面";
        StartPosition = FormStartPosition.CenterParent;
        MinimumSize = new Size(420, 520);
        Size = new Size(480, 650);
        Font = new Font("Microsoft YaHei UI", 9F);
        BackColor = Color.FromArgb(245, 247, 250);
        FormBorderStyle = FormBorderStyle.Sizable;

        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(14), ColumnCount = 1, RowCount = 5 };
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        Controls.Add(layout);

        var header = new Label { Text = $"该文件共 {pageCount} 页。勾选需要处理（合并或删除）的页面：", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, ForeColor = Color.FromArgb(45, 62, 82) };
        layout.Controls.Add(header, 0, 0);

        var quick = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, FlowDirection = FlowDirection.LeftToRight };
        _rangeInput.Width = 210; _rangeInput.Height = 30; _rangeInput.PlaceholderText = "快速输入，例如 2-5,8,11-13"; _rangeInput.Text = existingExpression;
        var applyRange = new Button { Text = "按范围勾选", Width = 105, Height = 30 };
        applyRange.Click += (_, _) => ApplyRange(pageCount);
        quick.Controls.AddRange(new Control[] { _rangeInput, applyRange });
        layout.Controls.Add(quick, 0, 1);

        _pages.Dock = DockStyle.Fill;
        _pages.CheckOnClick = true;
        _pages.BorderStyle = BorderStyle.FixedSingle;
        _pages.BackColor = Color.White;
        for (int i = 1; i <= pageCount; i++) _pages.Items.Add($"第 {i} 页");
        try
        {
            if (!string.IsNullOrWhiteSpace(existingExpression))
                foreach (int page in PageSelection.Parse(existingExpression, pageCount)) _pages.SetItemChecked(page - 1, true);
        }
        catch { /* Invalid manual input is corrected by choosing pages in this dialog. */ }
        _pages.ItemCheck += (_, _) => BeginInvoke(new Action(UpdateCount));
        layout.Controls.Add(_pages, 0, 2);

        var quickActions = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.LeftToRight, WrapContents = false };
        var all = new Button { Text = "全选", Width = 72, Height = 28 };
        var none = new Button { Text = "全不选", Width = 80, Height = 28 };
        var invert = new Button { Text = "反选", Width = 72, Height = 28 };
        all.Click += (_, _) => SetAll(true);
        none.Click += (_, _) => SetAll(false);
        invert.Click += (_, _) => { for (int i = 0; i < _pages.Items.Count; i++) _pages.SetItemChecked(i, !_pages.GetItemChecked(i)); UpdateCount(); };
        quickActions.Controls.AddRange(new Control[] { all, none, invert, _countLabel });
        _countLabel.AutoSize = true; _countLabel.Padding = new Padding(12, 6, 0, 0);
        layout.Controls.Add(quickActions, 0, 3);

        var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft };
        var ok = new Button { Text = "确定", Width = 90, Height = 34, DialogResult = DialogResult.OK };
        var cancel = new Button { Text = "取消", Width = 90, Height = 34, DialogResult = DialogResult.Cancel };
        ok.Click += (_, _) =>
        {
            var selected = Enumerable.Range(1, _pages.Items.Count).Where(n => _pages.GetItemChecked(n - 1)).ToList();
            SelectedExpression = PageSelection.Compress(selected);
        };
        buttons.Controls.AddRange(new Control[] { ok, cancel });
        layout.Controls.Add(buttons, 0, 4);
        AcceptButton = ok; CancelButton = cancel;
        UpdateCount();
    }

    private void ApplyRange(int pageCount)
    {
        try
        {
            var selected = PageSelection.Parse(_rangeInput.Text, pageCount).ToHashSet();
            for (int i = 0; i < _pages.Items.Count; i++) _pages.SetItemChecked(i, selected.Contains(i + 1));
            UpdateCount();
        }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, "页码范围无效", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
    }

    private void SetAll(bool value)
    {
        for (int i = 0; i < _pages.Items.Count; i++) _pages.SetItemChecked(i, value);
        UpdateCount();
    }

    private void UpdateCount() => _countLabel.Text = $"已选 {_pages.CheckedItems.Count} 页";
}

internal static class WordAutomation
{
    private const int WdStatisticPages = 2;
    private const int WdGoToPage = 1;
    private const int WdGoToAbsolute = 1;
    private const int WdDoNotSaveChanges = 0;
    private const int WdFormatDocumentDefault = 16;
    private const int WdFormatOriginalFormatting = 16;
    private const int WdSectionBreakNextPage = 2;
    private const int WdHeaderFooterPrimary = 1;
    private const int WdHeaderFooterFirstPage = 2;
    private const int WdHeaderFooterEvenPages = 3;
    private const int MsoAutomationSecurityForceDisable = 3;

    public static Task RunStaAsync(Action action)
    {
        return RunStaAsync(() =>
        {
            action();
            return true;
        });
    }

    public static Task<T> RunStaAsync<T>(Func<T> action)
    {
        var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            try { tcs.SetResult(action()); }
            catch (Exception ex) { tcs.SetException(ex); }
        });
        thread.IsBackground = true;
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        return tcs.Task;
    }

    public static List<DocumentItem> ReadPageCounts(List<string> paths)
    {
        dynamic app = CreateWord();
        var result = new List<DocumentItem>();
        try
        {
            foreach (var path in paths)
            {
                dynamic? doc = null;
                try
                {
                    doc = app.Documents.Open(FileName: path, ConfirmConversions: false, ReadOnly: true, AddToRecentFiles: false, Visible: false, OpenAndRepair: true, NoEncodingDialog: true);
                    doc.Repaginate();
                    int pages = Convert.ToInt32(doc.ComputeStatistics(WdStatisticPages));
                    result.Add(new DocumentItem { Path = path, PageCount = pages, Pages = "", Status = pages > 0 ? "待设置页码" : "无法读取页数" });
                }
                catch (Exception ex)
                {
                    result.Add(new DocumentItem { Path = path, PageCount = 0, Status = "读取失败：" + ex.Message });
                }
                finally { CloseDocument(doc, false); }
            }
        }
        finally { QuitWord(app); }
        return result;
    }

    public static void MergePages(List<(DocumentItem Item, List<int> Pages)> selections, string outputPath, Action<int> progress)
    {
        dynamic app = CreateWord();
        dynamic? target = null;
        var opened = new List<dynamic>();
        int done = 0;
        try
        {
            target = app.Documents.Add();
            foreach (var selection in selections)
            {
                dynamic source = app.Documents.Open(FileName: selection.Item.Path, ConfirmConversions: false, ReadOnly: true, AddToRecentFiles: false, Visible: false, OpenAndRepair: true, NoEncodingDialog: true);
                opened.Add(source);
                source.Repaginate();
                int actualPages = Convert.ToInt32(source.ComputeStatistics(WdStatisticPages));
                foreach (int page in selection.Pages)
                {
                    if (page > actualPages) throw new InvalidOperationException($"文件 {selection.Item.FileName} 的实际页数已变化，当前只有 {actualPages} 页，无法处理第 {page} 页。");
                    dynamic startRange = source.GoTo(WdGoToPage, WdGoToAbsolute, page);
                    int start = Convert.ToInt32(startRange.Start);
                    int end;
                    if (page < actualPages)
                    {
                        dynamic nextRange = source.GoTo(WdGoToPage, WdGoToAbsolute, page + 1);
                        end = Convert.ToInt32(nextRange.Start);
                        ReleaseCom(nextRange);
                    }
                    else end = Math.Max(start, Convert.ToInt32(source.Content.End) - 1);
                    if (end < start) throw new InvalidOperationException($"无法识别 {selection.Item.FileName} 第 {page} 页的内容范围。");
                    dynamic pageRange = source.Range(start, end);
                    int sectionNumber = 1;
                    try { sectionNumber = Convert.ToInt32(startRange.Information[2]); } catch { }
                    if (sectionNumber < 1 || sectionNumber > Convert.ToInt32(source.Sections.Count)) sectionNumber = 1;
                    dynamic sourceSection = source.Sections[sectionNumber];
                    bool isFirstPageOfSection = false;
                    try
                    {
                        int activePage = Convert.ToInt32(startRange.Information[3]);
                        dynamic sectionRange = sourceSection.Range;
                        dynamic sectionStart = source.Range(Convert.ToInt32(sectionRange.Start), Convert.ToInt32(sectionRange.Start));
                        int sectionFirstPage = Convert.ToInt32(sectionStart.Information[3]);
                        isFirstPageOfSection = activePage == sectionFirstPage;
                        ReleaseCom(sectionStart); ReleaseCom(sectionRange);
                    }
                    catch { }

                    if (done > 0)
                    {
                        dynamic endRange = target.Range(Math.Max(0, Convert.ToInt32(target.Content.End) - 1), Math.Max(0, Convert.ToInt32(target.Content.End) - 1));
                        endRange.InsertBreak(WdSectionBreakNextPage);
                        ReleaseCom(endRange);
                    }
                    dynamic destSection = target.Sections[target.Sections.Count];
                    CopyPageSetup(sourceSection.PageSetup, destSection.PageSetup, isFirstPageOfSection);
                    CopyHeadersAndFooters(sourceSection, destSection);

                    int insertAt = Math.Max(0, Convert.ToInt32(target.Content.End) - 1);
                    dynamic insertRange = target.Range(insertAt, insertAt);
                    // Paste using Word's native "Keep Source Formatting" behavior.
                    // This allows Word to import/rename conflicting source styles instead of
                    // flattening them into the destination document's same-named styles.
                    pageRange.Copy();
                    insertRange.PasteAndFormat(WdFormatOriginalFormatting);
                    done++; progress(done);
                    ReleaseCom(insertRange); ReleaseCom(destSection); ReleaseCom(sourceSection); ReleaseCom(pageRange); ReleaseCom(startRange);
                }
            }
            target.SaveAs2(FileName: outputPath, FileFormat: WdFormatDocumentDefault, AddToRecentFiles: false);
        }
        finally
        {
            foreach (var doc in opened) CloseDocument(doc, false);
            CloseDocument(target, false);
            QuitWord(app);
        }
    }

    public static List<string> DeletePagesToCopies(List<(DocumentItem Item, List<int> Pages)> selections, string outputFolder, Action<int> progress)
    {
        dynamic app = CreateWord();
        var outputs = new List<string>();
        try
        {
            int fileIndex = 0;
            foreach (var selection in selections)
            {
                var sourcePath = selection.Item.Path;
                string ext = System.IO.Path.GetExtension(sourcePath);
                string baseName = System.IO.Path.GetFileNameWithoutExtension(sourcePath);
                string outputPath = System.IO.Path.Combine(outputFolder, baseName + "_已删除指定页" + ext);
                int suffix = 2;
                while (File.Exists(outputPath)) outputPath = System.IO.Path.Combine(outputFolder, baseName + $"_已删除指定页_{suffix++}" + ext);
                File.Copy(sourcePath, outputPath, false);
                try { File.SetAttributes(outputPath, File.GetAttributes(outputPath) & ~FileAttributes.ReadOnly); } catch { }

                dynamic? doc = null;
                try
                {
                    doc = app.Documents.Open(FileName: outputPath, ConfirmConversions: false, ReadOnly: false, AddToRecentFiles: false, Visible: false, OpenAndRepair: true, NoEncodingDialog: true);
                    doc.Repaginate();
                    int pageCount = Convert.ToInt32(doc.ComputeStatistics(WdStatisticPages));
                    if (selection.Pages.Any(p => p > pageCount)) throw new InvalidOperationException($"文件 {selection.Item.FileName} 的实际页数已变化，当前只有 {pageCount} 页，请重新添加文件并刷新页数。");
                    if (selection.Pages.Count >= pageCount) throw new InvalidOperationException($"{selection.Item.FileName} 不能删除全部 {pageCount} 页；Word 文档至少需要保留一个段落标记。");
                    foreach (int page in selection.Pages.OrderByDescending(x => x))
                    {
                        doc.Repaginate();
                        int currentPages = Convert.ToInt32(doc.ComputeStatistics(WdStatisticPages));
                        if (page > currentPages) continue;
                        dynamic startRange = doc.GoTo(WdGoToPage, WdGoToAbsolute, page);
                        int start = Convert.ToInt32(startRange.Start);
                        int end = page < currentPages
                            ? Convert.ToInt32(doc.GoTo(WdGoToPage, WdGoToAbsolute, page + 1).Start)
                            : Math.Max(start, Convert.ToInt32(doc.Content.End) - 1);
                        if (end > start)
                        {
                            dynamic pageRange = doc.Range(start, end);
                            pageRange.Delete();
                            ReleaseCom(pageRange);
                        }
                        ReleaseCom(startRange);
                    }
                    doc.Save();
                    outputs.Add(outputPath);
                }
                catch
                {
                    try { if (File.Exists(outputPath)) File.Delete(outputPath); } catch { }
                    throw;
                }
                finally { CloseDocument(doc, false); }
                fileIndex++; progress(fileIndex);
            }
        }
        finally { QuitWord(app); }
        return outputs;
    }

    private static dynamic CreateWord()
    {
        Type? wordType = Type.GetTypeFromProgID("Word.Application");
        if (wordType == null) throw new InvalidOperationException("没有检测到 Microsoft Word。请先安装桌面版 Microsoft Word（Microsoft 365 或 Office 2016 及以上版本）。");
        dynamic app = Activator.CreateInstance(wordType)!;
        app.Visible = false;
        app.DisplayAlerts = 0;
        app.ScreenUpdating = false;
        try { app.AutomationSecurity = MsoAutomationSecurityForceDisable; } catch { }
        return app;
    }

    private static void CopyPageSetup(dynamic source, dynamic destination, bool isFirstPageOfSourceSection)
    {
        string[] properties = {
            "PaperSize", "Orientation", "PageWidth", "PageHeight",
            "TopMargin", "BottomMargin", "LeftMargin", "RightMargin", "Gutter", "GutterPos",
            "HeaderDistance", "FooterDistance", "MirrorMargins", "SuppressEndnotes",
            "VerticalAlignment", "SectionStart", "DifferentFirstPageHeaderFooter",
            "OddAndEvenPagesHeaderFooter", "TwoPagesOnOne", "BookFoldPrinting", "BookFoldRevPrinting"
        };
        foreach (var property in properties)
        {
            try { destination.GetType().InvokeMember(property, System.Reflection.BindingFlags.SetProperty, null, destination, new[] { source.GetType().InvokeMember(property, System.Reflection.BindingFlags.GetProperty, null, source, null) }); }
            catch { }
        }
        // A selected page that was not the first page of its source section must use the source's primary header/footer.
        try
        {
            bool useDifferentFirstPage = isFirstPageOfSourceSection && Convert.ToBoolean(source.DifferentFirstPageHeaderFooter);
            destination.DifferentFirstPageHeaderFooter = useDifferentFirstPage;
        }
        catch { }
    }

    private static void CopyHeadersAndFooters(dynamic sourceSection, dynamic destinationSection)
    {
        foreach (int index in new[] { WdHeaderFooterPrimary, WdHeaderFooterFirstPage, WdHeaderFooterEvenPages })
        {
            try
            {
                dynamic srcHeader = sourceSection.Headers[index];
                dynamic dstHeader = destinationSection.Headers[index];
                try { dstHeader.LinkToPrevious = false; } catch { }
                srcHeader.Range.Copy();
                dstHeader.Range.PasteAndFormat(WdFormatOriginalFormatting);
                ReleaseCom(srcHeader); ReleaseCom(dstHeader);
            }
            catch { }
            try
            {
                dynamic srcFooter = sourceSection.Footers[index];
                dynamic dstFooter = destinationSection.Footers[index];
                try { dstFooter.LinkToPrevious = false; } catch { }
                srcFooter.Range.Copy();
                dstFooter.Range.PasteAndFormat(WdFormatOriginalFormatting);
                ReleaseCom(srcFooter); ReleaseCom(dstFooter);
            }
            catch { }
        }
    }

    private static void CloseDocument(dynamic? doc, bool save)
    {
        if (doc == null) return;
        try { doc.Close(save ? -1 : WdDoNotSaveChanges); } catch { }
        ReleaseCom(doc);
    }

    private static void QuitWord(dynamic? app)
    {
        if (app == null) return;
        try { app.Quit(WdDoNotSaveChanges); } catch { }
        ReleaseCom(app);
    }

    private static void ReleaseCom(object? obj)
    {
        if (obj == null || !Marshal.IsComObject(obj)) return;
        try { Marshal.FinalReleaseComObject(obj); } catch { }
    }
}


internal static class DocumentOrder
{
    public static void Move<T>(IList<T> items, int oldIndex, int newIndex)
    {
        if (oldIndex < 0 || oldIndex >= items.Count) throw new ArgumentOutOfRangeException(nameof(oldIndex));
        if (newIndex < 0 || newIndex >= items.Count) throw new ArgumentOutOfRangeException(nameof(newIndex));
        if (oldIndex == newIndex) return;
        var item = items[oldIndex];
        items.RemoveAt(oldIndex);
        items.Insert(newIndex, item);
    }
}

internal static class SelfTests
{
    public static int Run()
    {
        var tests = new (string Name, Action Run)[]
        {
            ("连续页选择", () => AssertEqual("2,3,4,5", string.Join(",", PageSelection.Parse("2-5", 13)))),
            ("不连续页选择", () => AssertEqual("2,3,4,5,8,11,12,13", string.Join(",", PageSelection.Parse("2-5,8,11-13", 13)))),
            ("中文分隔符", () => AssertEqual("1,3,6,7", string.Join(",", PageSelection.Parse("1，3；6-7", 13)))),
            ("重复页去重", () => AssertEqual("2,3,4", string.Join(",", PageSelection.Parse("2-4,3,2", 13)))),
            ("范围压缩", () => AssertEqual("1-3,5,8-9", PageSelection.Compress(new[] { 1, 2, 3, 5, 8, 9 }))),
            ("文件上移/下移排序", () =>
            {
                var order = new List<string> { "A", "B", "C" };
                DocumentOrder.Move(order, 2, 0);
                AssertEqual("C,A,B", string.Join(",", order));
                DocumentOrder.Move(order, 0, 2);
                AssertEqual("A,B,C", string.Join(",", order));
            }),
            ("非法页码被拒绝", () => AssertThrows(() => PageSelection.Parse("0", 13))),
            ("超出总页数被拒绝", () => AssertThrows(() => PageSelection.Parse("14", 13))),
            ("反向页码范围被拒绝", () => AssertThrows(() => PageSelection.Parse("5-2", 13)))
        };
        int failed = 0;
        foreach (var test in tests)
        {
            try { test.Run(); Console.WriteLine($"PASS {test.Name}"); }
            catch (Exception ex) { failed++; Console.Error.WriteLine($"FAIL {test.Name}: {ex.Message}"); }
        }
        Console.WriteLine($"自检结果：{tests.Length - failed}/{tests.Length} 项通过。");
        return failed == 0 ? 0 : 1;
    }

    private static void AssertEqual(string expected, string actual)
    {
        if (!string.Equals(expected, actual, StringComparison.Ordinal)) throw new Exception($"期望 {expected}，实际 {actual}");
    }

    private static void AssertThrows(Action action)
    {
        try { action(); } catch (FormatException) { return; }
        throw new Exception("期望抛出 FormatException，但没有抛出。");
    }
}