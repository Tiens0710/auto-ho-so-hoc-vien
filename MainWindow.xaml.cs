using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using Microsoft.Win32;
using CmeDesktop.Aivanban;
using CmeDesktop.Omr;

namespace CmeDesktop;

public partial class MainWindow : Window
{
    private CourseWorkbook? course;
    private string? output;
    private readonly FormChoice[] choices = ExportService.Forms.Select(f => new FormChoice(f)).ToArray();
    private FieldRow[] fields = [];
    private DocumentRow[] documents = [];
    private bool busy;
    private AivanbanView? aivanban;

    public MainWindow()
    {
        InitializeComponent();
        AdmissionForms.ItemsSource = choices.Where(c => c.Form.Admission);
        OutcomeForms.ItemsSource = choices.Where(c => !c.Form.Admission);
        Refresh();
    }

    private void OnAbout(object sender, RoutedEventArgs e)
    {
        var version = typeof(MainWindow).Assembly.GetName().Version?.ToString(3);
        MessageBox.Show(this,
            $"MTPC · Phiên bản {version}\nTrường Trung cấp Miền Tây\n\nHồ sơ lớp học xuất Word và Excel. AIVANBAN xuất PDF và ZIP. Chấm trắc nghiệm đọc phiếu MTPC 40 câu từ ảnh. Phần nhập và xuất dữ liệu chạy trên máy.",
            "Giới thiệu ứng dụng", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private void OnCmeModule(object sender, RoutedEventArgs e) => SelectCme();

    private void OnAivanbanModule(object sender, RoutedEventArgs e) => SelectAivanban();

    internal void SelectCme()
    {
        OmrModule.Visibility = Visibility.Collapsed;
        OmrModuleButton.Style = (Style)FindResource("Action");
        AivanbanModule.Visibility = Visibility.Collapsed;
        CmeModule.Visibility = Visibility.Visible;
        CmeModuleButton.Style = (Style)FindResource("Primary");
        AivanbanModuleButton.Style = (Style)FindResource("Action");
        AllowDrop = true;
    }

    internal AivanbanView SelectAivanban(string? preferencesPath = null)
    {
        if (aivanban is null)
        {
            aivanban = preferencesPath is null ? new AivanbanView() : new AivanbanView(preferencesPath);
            AivanbanModule.Content = aivanban;
        }
        CmeModule.Visibility = Visibility.Collapsed;
        AivanbanModule.Visibility = Visibility.Visible;
        OmrModule.Visibility = Visibility.Collapsed;
        OmrModuleButton.Style = (Style)FindResource("Action");
        CmeModuleButton.Style = (Style)FindResource("Action");
        AivanbanModuleButton.Style = (Style)FindResource("Primary");
        AllowDrop = false;
        return aivanban;
    }

    private void OnOmrModule(object sender, RoutedEventArgs e) => SelectOmr();

    internal void SelectOmr()
    {
        OmrModule.Content ??= new OmrView();
        CmeModule.Visibility = Visibility.Collapsed;
        AivanbanModule.Visibility = Visibility.Collapsed;
        OmrModule.Visibility = Visibility.Visible;
        CmeModuleButton.Style = (Style)FindResource("Action");
        AivanbanModuleButton.Style = (Style)FindResource("Action");
        OmrModuleButton.Style = (Style)FindResource("Primary");
        AllowDrop = false;
    }

    private async void OnImportRoster(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog { Filter = "Danh sách học viên (*.xlsx)|*.xlsx" };
        if (dialog.ShowDialog(this) != true) return;
        if (course is { Learners.Count: > 0 } && MessageBox.Show(this,
            "Thay danh sách đang hiển thị bằng danh sách trong tệp đã chọn?", "Nhập danh sách học viên",
            MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes) return;
        await Import(dialog.FileName, learnersOnly: true);
    }

    private async void OnOpen(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog { Filter = "Tệp Excel (*.xlsx)|*.xlsx" };
        if (dialog.ShowDialog(this) == true) await Import(dialog.FileName);
    }

    private static string? DroppedFile(DragEventArgs e) =>
        e.Data.GetData(DataFormats.FileDrop) is string[] { Length: 1 } files &&
        string.Equals(Path.GetExtension(files[0]), ".xlsx", StringComparison.OrdinalIgnoreCase) ? files[0] : null;

    private string? CopyableWorkbook(DragEventArgs e) =>
        !busy && (e.AllowedEffects & DragDropEffects.Copy) != 0 ? DroppedFile(e) : null;

    private void OnPreviewFileDrag(object sender, DragEventArgs e)
    {
        if (!AllowDrop) return;
        e.Effects = CopyableWorkbook(e) is not null ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private async void OnPreviewFileDrop(object sender, DragEventArgs e)
    {
        if (!AllowDrop) return;
        var file = CopyableWorkbook(e);
        e.Effects = file is not null ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
        if (file is not null) await Import(file);
    }

    internal async Task Import(string file, bool learnersOnly = false)
    {
        if (busy) return;
        if (learnersOnly) CommitEdits();
        busy = true;
        Refresh();
        Status.Text = "Đang đọc Excel…";
        try
        {
            var imported = await Task.Run(() => CourseWorkbook.Read(file));
            if (learnersOnly && course is { } existing)
            {
                if (imported.Learners.Count == 0)
                    throw new InvalidDataException("Tệp chưa có dòng học viên. Danh sách hiện tại vẫn được giữ.");
                existing.Learners.Clear();
                existing.Learners.AddRange(imported.Learners);
                imported = existing;
            }
            course = imported;
            fields = CourseWorkbook.CourseFields.Select(f => new FieldRow(f.Key, f.Label, imported.Get(f.Key))).ToArray();
            documents = ExportService.Forms.Where(f => f.Code.Length > 0)
                .Select(f => new DocumentRow(f.Key, f.Title, imported.Document(f.Key))).ToArray();
            CourseGrid.ItemsSource = fields;
            DocumentGrid.ItemsSource = documents;
            People.ItemsSource = imported.Learners.ToArray();
            if (!learnersOnly) SourceName.Text = Path.GetFileName(file);
            SourceHint.Text = learnersOnly ? $"Danh sách học viên: {Path.GetFileName(file)}" : "Tệp Excel đã nhập";
            Counts.Text = $"{imported.Learners.Count} học viên";
            Details.SelectedIndex = 0;
            output = null;
            ShowOutput.Visibility = Visibility.Collapsed;
            Status.Text = imported.Learners.Count > 0 ? "Đã nhập dữ liệu. Chọn văn bản để xuất." : "Bảng học viên chưa có dữ liệu.";
        }
        catch (Exception ex)
        {
            Status.Text = "Không đọc được Excel. " + ex.Message;
        }
        finally
        {
            busy = false;
            Refresh();
        }
    }

    private void OnTemplate(object sender, RoutedEventArgs e)
    {
        var dialog = new SaveFileDialog { Filter = "Tệp Excel (*.xlsx)|*.xlsx", FileName = "Mau-ho-so-CME.xlsx" };
        if (dialog.ShowDialog(this) != true) return;
        try
        {
            CourseWorkbook.CreateQuickTemplate(dialog.FileName);
            Status.Text = $"Đã lưu mẫu {Path.GetFileName(dialog.FileName)}.";
        }
        catch (Exception ex) { Status.Text = "Không lưu được mẫu. " + ex.Message; }
    }

    private async void OnExport(object sender, RoutedEventArgs e)
    {
        if (course is not { Learners.Count: > 0 } input || busy) return;
        CommitEdits();
        var selected = Selected();
        if (selected.Length == 0) return;
        var dialog = new OpenFolderDialog { Title = "Chọn thư mục lưu bộ hồ sơ" };
        if (dialog.ShowDialog(this) != true) return;
        var draft = input.Validate(selected).Count > 0;
        var omitEthnicity = OmitEthnicity.IsChecked == true;
        busy = true;
        Details.IsEnabled = false;
        Refresh();
        Status.Text = "Đang tạo bộ hồ sơ…";
        try
        {
            output = await Task.Run(() => ExportService.Export(input, selected, dialog.FolderName, omitEthnicity));
            ShowOutput.Visibility = Visibility.Visible;
            Status.Text = $"Đã xuất {selected.Length} văn bản{(draft ? " dự thảo" : "")} vào {output}.";
        }
        catch (Exception ex) { Status.Text = "Không xuất được bộ hồ sơ. " + ex.Message; }
        finally
        {
            busy = false;
            Details.IsEnabled = true;
            Refresh();
        }
    }

    private void OnShowOutput(object sender, RoutedEventArgs e)
    {
        if (output is null) return;
        try { Process.Start(new ProcessStartInfo(output) { UseShellExecute = true }); }
        catch (Exception ex) { Status.Text = ex.Message; }
    }

    private void OnFieldEdited(object sender, DataGridCellEditEndingEventArgs e) =>
        Dispatcher.BeginInvoke(Refresh, DispatcherPriority.Background);

    private void CommitEdits()
    {
        foreach (var grid in new[] { CourseGrid, DocumentGrid })
        {
            grid.CommitEdit(DataGridEditingUnit.Cell, true);
            grid.CommitEdit(DataGridEditingUnit.Row, true);
        }
        Refresh();
    }

    private void OnSelectionChanged(object sender, RoutedEventArgs e) =>
        Dispatcher.BeginInvoke(Refresh, DispatcherPriority.Background);

    private FormDefinition[] Selected() => choices.Where(c => c.Selected).Select(c => c.Form).ToArray();

    private void Refresh()
    {
        var selected = Selected();
        SelectedLabel.Text = $"{selected.Length}/{choices.Length} mẫu";
        var hasCourse = course is not null;
        var hasLearners = course is { Learners.Count: > 0 };
        People.Visibility = hasLearners ? Visibility.Visible : Visibility.Collapsed;
        EmptyRoster.Visibility = hasLearners ? Visibility.Collapsed : Visibility.Visible;
        EmptyRosterTitle.Text = hasCourse ? "Tệp chưa có dòng học viên" : "Chưa có danh sách học viên";
        EmptyRosterHint.Text = hasCourse
            ? "Bấm Nhập danh sách học viên để lấy dữ liệu từ Excel có sẵn."
            : "Kéo tệp .xlsx từ File Explorer vào đây hoặc bấm Chọn Excel.";
        CourseGrid.Visibility = hasCourse ? Visibility.Visible : Visibility.Collapsed;
        EmptyCourse.Visibility = hasCourse ? Visibility.Collapsed : Visibility.Visible;
        DocumentGrid.Visibility = hasCourse ? Visibility.Visible : Visibility.Collapsed;
        DocumentHint.Text = hasCourse
            ? "Bấm đúp vào ô để nhập số và ngày (dd/mm/yyyy). App tự thêm ký hiệu nếu bạn chỉ nhập phần số."
            : "Chọn Excel để nhập số và ngày ban hành.";
        OpenExcel.IsEnabled = !busy;
        OpenExcel.Visibility = hasCourse ? Visibility.Collapsed : Visibility.Visible;
        ImportStrip.Visibility = hasCourse ? Visibility.Visible : Visibility.Collapsed;
        ChangeWorkbook.IsEnabled = ImportRoster.IsEnabled = ImportEmptyRoster.IsEnabled = !busy;
        ImportEmptyRoster.Visibility = hasCourse && !hasLearners ? Visibility.Visible : Visibility.Collapsed;
        if (course is not null && !busy)
        {
            foreach (var row in fields) course.Fields[row.Key] = row.Value.Trim();
            foreach (var row in documents)
                course.Documents[row.Key] = course.Document(row.Key) with { Number = row.Number.Trim(), Date = row.Date.Trim() };
        }
        var issues = !busy ? course?.Validate(selected) : null;
        Issues.ItemsSource = issues;
        EmptyIssues.Visibility = issues is { Count: > 0 } ? Visibility.Collapsed : Visibility.Visible;
        EmptyIssues.Text = !hasCourse ? "Các mục cần bổ sung sẽ xuất hiện sau khi nhập Excel."
            : busy ? "Đang xử lý dữ liệu…" : "Đã đủ thông tin cho các mẫu đang chọn.";
        IssueTab.Header = issues is { Count: > 0 } ? $"Cần bổ sung ({issues.Count})" : "Cần bổ sung";
        ExportButton.IsEnabled = !busy && course is { Learners.Count: > 0 } && selected.Length != 0;
        ExportButton.Content = issues is { Count: > 0 } ? "Xuất bản dự thảo" : "Xuất hồ sơ";
    }

    private sealed record FieldRow(string Key, string Label, string Initial)
    {
        public string Value { get; set; } = Initial;
    }

    private sealed record DocumentRow(string Key, string Title, DocumentInfo Initial)
    {
        public string Number { get; set; } = Initial.Number;
        public string Date { get; set; } = Initial.Date;
    }

    private sealed record FormChoice(FormDefinition Form)
    {
        public bool Selected { get; set; } = true;
    }
}
