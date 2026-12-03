using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;

namespace CmeDesktop.Aivanban;

public partial class AivanbanView : UserControl
{
    private VocationalWorkbook? book;
    private bool busy;
    private bool restoringSelection;
    private readonly string preferencesPath;
    private readonly ExcelColumns columnPreferences;
    private string? lastExcelPath;
    private readonly Dictionary<string, int[]> presets = new(StringComparer.Ordinal);

    public AivanbanView() : this(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "HoSoLopHoc", "Aivanban", "export-preferences.json")) { }

    internal AivanbanView(string preferencesPath)
    {
        this.preferencesPath = preferencesPath;
        columnPreferences = new ExcelColumns(Path.Combine(Path.GetDirectoryName(preferencesPath)!, "excel-column-mappings.json"));
        var saved = ReadPreferences();
        InitializeComponent();
        foreach (var (level, forms) in saved?.Presets ?? [])
            if (VocationalForms.Levels.Contains(level) && forms is not null) presets[level] = forms;
        Level.ItemsSource = VocationalForms.Levels;
        Level.SelectedItem = saved is not null && VocationalForms.Levels.Contains(saved.Level) ? saved.Level : "Trung cấp";
    }

    private record ExportPreferences(string Level, Dictionary<string, int[]> Presets);

    private ExportPreferences? ReadPreferences()
    {
        try
        {
            return File.Exists(preferencesPath)
                ? JsonSerializer.Deserialize<ExportPreferences>(File.ReadAllText(preferencesPath)) : null;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException)
        {
            return null;
        }
    }

    private void SavePreferences()
    {
        var selection = Forms.SelectedItems.Cast<VocationalForm>().Select(f => f.Number).Order().ToArray();
        if (selection.Length > 0) presets[SelectedLevel] = selection;
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(preferencesPath)!);
            var temp = preferencesPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                File.WriteAllText(temp, JsonSerializer.Serialize(new ExportPreferences(SelectedLevel, presets)));
                File.Move(temp, preferencesPath, overwrite: true);
            }
            finally
            {
                if (File.Exists(temp)) File.Delete(temp);
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // A failed preference write does not prevent importing or exporting a dossier.
        }
    }

    private string SelectedLevel => (string)Level.SelectedItem;

    private void OnLevelChanged(object sender, SelectionChangedEventArgs e)
    {
        if (Level.SelectedItem is not string level) return;
        var forms = VocationalForms.For(level);
        restoringSelection = true;
        try
        {
            Forms.ItemsSource = forms;
            if (presets.TryGetValue(level, out var numbers))
                foreach (var form in forms.Where(f => numbers.Contains(f.Number))) Forms.SelectedItems.Add(form);
            if (Forms.SelectedItems.Count == 0) Forms.SelectAll();
        }
        finally { restoringSelection = false; }
        SavePreferences();
        Refresh();
    }

    private void OnFormChanged(object sender, SelectionChangedEventArgs e)
    {
        if (restoringSelection) return;
        if (Forms is not null && Level.SelectedItem is string) SavePreferences();
        Refresh();
    }

    private void OnSelectAll(object sender, RoutedEventArgs e) => Forms.SelectAll();

    private void Refresh()
    {
        if (Forms is null || Export is null) return;
        var selected = Forms.SelectedItems.Cast<VocationalForm>().ToArray();
        Preview.IsEnabled = !busy && selected.Length > 0;
        SelectAllForms.IsEnabled = !busy && selected.Length < Forms.Items.Count;
        Export.Content = selected.Length == Forms.Items.Count ? "Xuất cả bộ ZIP" : $"Xuất {selected.Length} mẫu ZIP";
        Forms.IsEnabled = !busy;
        Export.IsEnabled = !busy && selected.Length > 0 && book is { Learners.Count: > 0, Errors.Count: 0 };
        var hasFile = lastExcelPath is not null;
        ImportToolbar.Visibility = hasFile ? Visibility.Visible : Visibility.Collapsed;
        OpenExcel.Visibility = hasFile ? Visibility.Collapsed : Visibility.Visible;
        OpenExcel.IsEnabled = ChangeExcel.IsEnabled = !busy;
        MapExcel.IsEnabled = !busy && hasFile;
        Level.IsEnabled = !busy;
        if (book is null) return;
        var notes = new List<string>(book.Errors);
        foreach (var form in selected)
        {
            var missing = form.Sheets.Where(s => !book.Has(s)).ToArray();
            if (missing.Length > 0) notes.Add($"Mẫu {form.Number:00} · Thiếu dữ liệu {string.Join(", ", missing)}.");
        }
        if (notes.Count == 0) notes.Add("Không thấy mục cần bổ sung trong các mẫu đã chọn.");
        Review.ItemsSource = notes;
        ReviewTab.Header = book.Errors.Count == 0 ? "Kiểm tra dữ liệu" : $"Kiểm tra dữ liệu ({book.Errors.Count} lỗi)";
    }

    private async void OnOpen(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog { Filter = "Tệp Excel (*.xlsx)|*.xlsx" };
        if (dialog.ShowDialog(Window.GetWindow(this)) == true) await ImportAsync(dialog.FileName);
    }

    private async void OnMapExcel(object sender, RoutedEventArgs e)
    {
        if (lastExcelPath is { } file) await ImportAsync(file, forceMapping: true);
    }

    internal async Task<int> ImportAsync(string path, bool forceMapping = false)
    {
        if (busy) return 0;
        busy = true;
        lastExcelPath = path;
        if (book is null)
        {
            FileLabel.Text = Path.GetFileName(path);
            Counts.Text = "Chưa nhập danh sách";
        }
        Refresh();
        Status.Text = "Đang đọc Excel…";
        try
        {
            var layouts = await Task.Run(() => VocationalWorkbook.Inspect(path));
            if (layouts.Length == 0) throw new InvalidDataException("Không tìm thấy hàng tiêu đề có ít nhất hai cột.");
            var remembered = layouts.Select(layout => (Layout: layout, Map: columnPreferences.Find(layout)))
                .FirstOrDefault(candidate => candidate.Map is not null);
            var selected = remembered.Layout ?? layouts[0];
            var mapping = remembered.Map ?? ExcelColumns.Suggest(selected);
            var save = false;
            if (forceMapping || !ExcelColumns.Complete(mapping))
            {
                var dialog = new ExcelMappingWindow(layouts, selected, columnPreferences) { Owner = Window.GetWindow(this) };
                if (dialog.ShowDialog() != true)
                {
                    Status.Text = "Đã hủy ghép cột. Bấm Ghép cột để thử lại.";
                    return 0;
                }
                selected = dialog.Layout;
                mapping = dialog.Mapping;
                save = dialog.Remember;
            }
            book = await Task.Run(() => VocationalWorkbook.Read(path, selected, mapping));
            var settingsSaved = !save || columnPreferences.Save(selected, mapping);
            FileLabel.Text = Path.GetFileName(path);
            Counts.Text = $"{book.Learners.Count} người học";
            Learners.ItemsSource = book.Learners;
            Learners.Visibility = book.Learners.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
            Empty.Visibility = book.Learners.Count > 0 ? Visibility.Collapsed : Visibility.Visible;
            DataTabs.SelectedItem = book.Errors.Count > 0 ? ReviewTab : LearnerTab;
            Status.Text = book.Errors.Count == 0
                ? "Excel hợp lệ. Có thể xuất ZIP ngay."
                : "Sửa các dòng báo lỗi trong Excel rồi nhập lại.";
            if (!settingsSaved) Status.Text += " Chưa lưu được cách ghép trên máy.";
            return book.Learners.Count;
        }
        catch (Exception ex)
        {
            Status.Text = "Không đọc được Excel. " + ex.Message;
            return 0;
        }
        finally
        {
            busy = false;
            Refresh();
        }
    }

    private static string? DropFile(DragEventArgs e) => e.Data.GetData(DataFormats.FileDrop) is string[] { Length: 1 } files &&
        Path.GetExtension(files[0]).Equals(".xlsx", StringComparison.OrdinalIgnoreCase) ? files[0] : null;

    private void OnDragOver(object sender, DragEventArgs e)
    {
        e.Handled = true;
        e.Effects = !busy && DropFile(e) is not null ? DragDropEffects.Copy : DragDropEffects.None;
    }

    private async void OnDrop(object sender, DragEventArgs e)
    {
        e.Handled = true;
        if (DropFile(e) is { } path) await ImportAsync(path);
    }

    private void OnTemplate(object sender, RoutedEventArgs e)
    {
        var dialog = new SaveFileDialog { FileName = "AIVANBAN-mau-du-lieu.xlsx", Filter = "Tệp Excel (*.xlsx)|*.xlsx" };
        if (dialog.ShowDialog(Window.GetWindow(this)) != true) return;
        try { VocationalWorkbook.SaveTemplate(dialog.FileName); Status.Text = "Đã lưu mẫu Excel."; }
        catch (Exception ex) { Status.Text = "Không lưu được mẫu. " + ex.Message; }
    }

    private async void OnPreview(object sender, RoutedEventArgs e)
    {
        if (Forms.SelectedItem is not VocationalForm form) return;
        var data = book is { Errors.Count: 0 } valid ? valid : new VocationalWorkbook();
        var level = SelectedLevel;
        busy = true;
        Refresh();
        Status.Text = "Đang dựng PDF xem trước…";
        try
        {
            var pdf = await VocationalPdf.RunAsync(() => VocationalPdf.Render(level, form, data));
            var preview = new PdfPreviewWindow(pdf, form) { Owner = Window.GetWindow(this) };
            preview.ShowDialog();
            Status.Text = "Đã tạo bản xem trước.";
        }
        catch (Exception ex) { Status.Text = "Không xem được PDF. " + ex.Message; }
        finally { busy = false; Refresh(); }
    }

    private async void OnExport(object sender, RoutedEventArgs e)
    {
        if (book is not { Learners.Count: > 0, Errors.Count: 0 } data) return;
        var selected = Forms.SelectedItems.Cast<VocationalForm>().ToArray();
        var level = SelectedLevel;
        var dialog = new SaveFileDialog { FileName = $"AIVANBAN - {level}.zip", Filter = "Bộ hồ sơ ZIP (*.zip)|*.zip" };
        if (dialog.ShowDialog(Window.GetWindow(this)) != true) return;
        busy = true;
        Refresh();
        Status.Text = "Đang tạo bộ hồ sơ PDF…";
        try
        {
            var output = dialog.FileName;
            await VocationalPdf.RunAsync(() =>
            {
                VocationalPdf.ExportArchive(output, level, data, selected);
                return selected.Length;
            });
            Status.Text = $"Đã xuất {selected.Length} PDF vào {Path.GetFileName(dialog.FileName)}.";
        }
        catch (Exception ex) { Status.Text = "Không xuất được hồ sơ. " + ex.Message; }
        finally { busy = false; Refresh(); }
    }
}
