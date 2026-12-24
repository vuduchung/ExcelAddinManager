using ExcelAddinManager.Models;
using ExcelAddinManager.Services;

namespace ExcelAddinManager;

public sealed class MainForm : Form
{
    private readonly AddinStore _store = new();
    private readonly ExcelAddinService _excel = new();
    private readonly List<AddinEntry> _entries;
    private readonly DataGridView _grid = new();
    private readonly TextBox _name = new();
    private readonly TextBox _path = new();
    private readonly ComboBox _scope = new();
    private readonly Label _status = new();

    public MainForm()
    {
        _entries = _store.Load();
        Text = "Excel Add-in Manager";
        MinimumSize = new Size(820, 570);
        Size = new Size(960, 650);
        StartPosition = FormStartPosition.CenterScreen;
        BackColor = Color.FromArgb(246, 248, 251);
        Font = new Font("Segoe UI", 10);
        BuildUi();
        RefreshGrid();
    }

    private void BuildUi()
    {
        var root = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(24), ColumnCount = 1, RowCount = 4 };
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 66));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 253));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
        Controls.Add(root);

        var header = new Panel { Dock = DockStyle.Fill };
        var title = new Label { Text = "Excel Add-in Manager", Font = new Font("Segoe UI", 20, FontStyle.Bold), ForeColor = Color.FromArgb(31, 55, 82), AutoSize = true, Location = new Point(0, 5) };
        var subtitle = new Label { Text = "Cài đặt và quản lý Add-in Excel (.xlam) nhanh chóng", ForeColor = Color.DimGray, AutoSize = true, Location = new Point(2, 40) };
        header.Controls.Add(title); header.Controls.Add(subtitle); root.Controls.Add(header, 0, 0);

        var panel = new GroupBox { Text = "Thêm Add-in mới / Tạo bộ cài EXE", Dock = DockStyle.Fill, Padding = new Padding(14), ForeColor = Color.FromArgb(31, 55, 82) };
        var form = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 4 };
        form.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 145));
        form.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        form.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));
        form.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        form.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        form.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        form.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        form.Controls.Add(MakeLabel("Tên hiển thị"), 0, 0);
        _name.Dock = DockStyle.Fill; form.Controls.Add(_name, 1, 0);
        form.Controls.Add(MakeLabel("File .xlam"), 0, 1);
        _path.Dock = DockStyle.Fill; form.Controls.Add(_path, 1, 1);
        var browse = MakeButton("Chọn file…", false); browse.Click += (_, _) => Browse(); form.Controls.Add(browse, 2, 1);
        form.Controls.Add(MakeLabel("Phạm vi cài"), 0, 2);
        _scope.Items.AddRange(["Tài khoản hiện tại", "Tất cả người dùng (cần quyền quản trị)"]);
        _scope.SelectedIndex = 0; _scope.Dock = DockStyle.Fill; form.Controls.Add(_scope, 1, 2);
        var add = MakeButton("Thêm vào Excel", true); add.Click += (_, _) => AddAddin(); form.Controls.Add(add, 2, 2);
        var package = MakeButton("Tạo EXE cài đặt độc lập (kèm file .xlam)", false);
        package.Dock = DockStyle.Fill; package.Click += (_, _) => CreateInstallerExe();
        form.Controls.Add(package, 1, 3); form.SetColumnSpan(package, 2);
        panel.Controls.Add(form); root.Controls.Add(panel, 0, 1);

        var listPanel = new GroupBox { Text = "Add-in đã quản lý", Dock = DockStyle.Fill, Padding = new Padding(10), ForeColor = Color.FromArgb(31, 55, 82) };
        _grid.Dock = DockStyle.Fill; _grid.ReadOnly = true; _grid.AllowUserToAddRows = false; _grid.AllowUserToDeleteRows = false;
        _grid.AutoGenerateColumns = false; _grid.RowHeadersVisible = false; _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        _grid.BackgroundColor = Color.White; _grid.BorderStyle = BorderStyle.None; _grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Tên Add-in", DataPropertyName = nameof(AddinEntry.Name), FillWeight = 28 });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Đường dẫn", DataPropertyName = nameof(AddinEntry.FilePath), FillWeight = 58 });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Trạng thái", DataPropertyName = nameof(AddinEntry.Enabled), FillWeight = 14 });
        listPanel.Controls.Add(_grid); root.Controls.Add(listPanel, 0, 2);

        var bottom = new Panel { Dock = DockStyle.Fill };
        _status.Text = "Sẵn sàng"; _status.ForeColor = Color.DimGray; _status.Dock = DockStyle.Left; _status.TextAlign = ContentAlignment.MiddleLeft;
        var buttons = new FlowLayoutPanel { Dock = DockStyle.Right, FlowDirection = FlowDirection.LeftToRight, WrapContents = false };
        var toggle = MakeButton("Bật / Tắt", false); toggle.Click += (_, _) => ToggleSelected();
        var remove = MakeButton("Gỡ Add-in", false); remove.Click += (_, _) => RemoveSelected();
        var refresh = MakeButton("Làm mới", false); refresh.Click += (_, _) => RefreshGrid();
        buttons.Controls.Add(toggle); buttons.Controls.Add(remove); buttons.Controls.Add(refresh);
        bottom.Controls.Add(_status); bottom.Controls.Add(buttons); root.Controls.Add(bottom, 0, 3);
    }

    private static Label MakeLabel(string text) => new() { Text = text, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, ForeColor = Color.FromArgb(55, 70, 90) };
    private static Button MakeButton(string text, bool primary) => new()
    {
        Text = text, Dock = DockStyle.Fill, Height = 36, FlatStyle = FlatStyle.Flat,
        BackColor = primary ? Color.FromArgb(22, 163, 74) : Color.White,
        ForeColor = primary ? Color.White : Color.FromArgb(35, 55, 75),
        FlatAppearance = { BorderColor = Color.FromArgb(210, 220, 230) },
        Margin = new Padding(4)
    };

    private void Browse()
    {
        using var dialog = new OpenFileDialog { Filter = "Excel Add-in (*.xlam)|*.xlam", Title = "Chọn Excel Add-in" };
        if (dialog.ShowDialog(this) == DialogResult.OK)
        {
            _path.Text = dialog.FileName;
            if (string.IsNullOrWhiteSpace(_name.Text)) _name.Text = Path.GetFileNameWithoutExtension(dialog.FileName);
        }
    }

    private void AddAddin()
    {
        if (!File.Exists(_path.Text) || !string.Equals(Path.GetExtension(_path.Text), ".xlam", StringComparison.OrdinalIgnoreCase))
        { MessageBox.Show(this, "Vui lòng chọn một file .xlam hợp lệ.", "Thiếu file", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
        if (string.IsNullOrWhiteSpace(_name.Text))
        { MessageBox.Show(this, "Vui lòng nhập tên Add-in.", "Thiếu tên", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }

        bool shared = _scope.SelectedIndex == 1;
        string folder = shared
            ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "ExcelAddinManager", "Addins")
            : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ExcelAddinManager", "Addins");
        try
        {
            Directory.CreateDirectory(folder);
            string destination = Path.Combine(folder, Path.GetFileName(_path.Text));
            if (!string.Equals(Path.GetFullPath(_path.Text), Path.GetFullPath(destination), StringComparison.OrdinalIgnoreCase))
                File.Copy(_path.Text, destination, true);
            _excel.Register(destination);

            var existing = _entries.FirstOrDefault(x => string.Equals(x.FilePath, destination, StringComparison.OrdinalIgnoreCase));
            if (existing is null) _entries.Add(new AddinEntry { Name = _name.Text.Trim(), FilePath = destination });
            else { existing.Name = _name.Text.Trim(); existing.Enabled = true; }
            _store.Save(_entries); RefreshGrid();
            _status.Text = "Đã đăng ký Add-in thành công.";
            MessageBox.Show(this, "Add-in đã được sao chép và đăng ký với Excel. Excel có thể cần mở lại để tải đầy đủ.", "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (UnauthorizedAccessException)
        {
            MessageBox.Show(this, "Không đủ quyền ghi vào thư mục dùng chung. Hãy chạy ứng dụng bằng quyền Administrator rồi thử lại.", "Cần quyền quản trị", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            _status.Text = "Có lỗi khi cài Add-in.";
            MessageBox.Show(this, "Không thể cài Add-in:\n" + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }


    private void CreateInstallerExe()
    {
        if (!File.Exists(_path.Text) || !string.Equals(Path.GetExtension(_path.Text), ".xlam", StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show(this, "Vui lòng chọn file .xlam hợp lệ trước.", "Thiếu file", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        using var dialog = new SaveFileDialog
        {
            Title = "Lưu bộ cài Excel Add-in",
            Filter = "Ứng dụng Windows (*.exe)|*.exe",
            FileName = Path.GetFileNameWithoutExtension(_path.Text) + "-Setup.exe",
            OverwritePrompt = true
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;

        string? pngIcon = null;
        using (var iconDialog = new OpenFileDialog
        {
            Title = "Chọn ảnh PNG làm biểu tượng cho bộ cài EXE (không bắt buộc)",
            Filter = "Ảnh PNG (*.png)|*.png",
            CheckFileExists = true,
            Multiselect = false
        })
        {
            if (iconDialog.ShowDialog(this) == DialogResult.OK)
                pngIcon = iconDialog.FileName;
        }

        try
        {
            InstallerPackageService.Create(_path.Text, dialog.FileName, pngIcon);
            _status.Text = "Đã tạo EXE cài đặt độc lập.";
            MessageBox.Show(this,
                "Đã tạo bộ cài EXE thành công:\n" + dialog.FileName +
                "\n\nBạn chỉ cần chép file EXE này sang máy Windows khác và chạy. Máy đích cần cài Microsoft Excel desktop.",
                "Tạo bộ cài thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "Không thể tạo bộ cài EXE:\n" + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private AddinEntry? Selected()
    {
        // The grid is bound to display-only copies; resolve the selected row
        // back to the real entry so toggle/remove operations persist correctly.
        int index = _grid.CurrentRow?.Index ?? -1;
        return index >= 0 && index < _entries.Count ? _entries[index] : null;
    }

    private void ToggleSelected()
    {
        var entry = Selected(); if (entry is null) return;
        try
        {
            if (entry.Enabled) _excel.Unregister(entry.FilePath);
            else _excel.Register(entry.FilePath);
            entry.Enabled = !entry.Enabled; _store.Save(_entries); RefreshGrid();
            _status.Text = entry.Enabled ? "Đã bật Add-in." : "Đã tắt Add-in.";
        }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error); }
    }

    private void RemoveSelected()
    {
        var entry = Selected(); if (entry is null) return;
        if (MessageBox.Show(this, $"Gỡ Add-in '{entry.Name}' khỏi Excel và xóa bản sao đã quản lý?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        try
        {
            _excel.Unregister(entry.FilePath);
            if (File.Exists(entry.FilePath)) File.Delete(entry.FilePath);
            _entries.Remove(entry); _store.Save(_entries); RefreshGrid(); _status.Text = "Đã gỡ Add-in.";
        }
        catch (Exception ex) { MessageBox.Show(this, "Không thể gỡ hoàn toàn: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error); }
    }

    private void RefreshGrid()
    {
        _grid.DataSource = null;
        _grid.DataSource = _entries.Select(x => new AddinEntry { Name = x.Name, FilePath = x.FilePath, Enabled = x.Enabled }).ToList();
    }
}
