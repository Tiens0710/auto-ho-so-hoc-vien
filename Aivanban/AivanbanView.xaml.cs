using System.IO;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;

namespace CmeDesktop.Aivanban;

public partial class AivanbanView : UserControl
{
    private VocationalWorkbook? book;
    private bool busy;

    public AivanbanView()
    {
        InitializeComponent();
        Level.ItemsSource = VocationalForms.Levels;
        Level.SelectedIndex = 1;
    }

    private string SelectedLevel => (string)Level.SelectedItem;

    private void OnLevelChanged(object sender, SelectionChangedEventArgs e)
    {
        if (Level.SelectedItem is not string level) return;
        Forms.ItemsSource = VocationalForms.For(level);
        Forms.SelectAll();
        Refresh();
    }

    private void OnFormChanged(object sender, SelectionChangedEventArgs e) => Refresh();

    private void Refresh()
    {
        if (Forms is null || Export is null) return;
        var selected = Forms.SelectedItems.Cast<VocationalForm>().ToArray();
        Preview.IsEnabled = !busy && selected.Length > 0;
        Export.IsEnabled = !busy && selected.Length > 0 && book is { Learners.Count: > 0, Errors.Count: 0 };
        OpenExcel.IsEnabled = !busy;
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

    internal async Task<int> ImportAsync(string path)
    {
        if (busy) return 0;
        busy = true;
        Refresh();
        Status.Text = "Đang đọc Excel…";
        try
        {
            book = await Task.Run(() => VocationalWorkbook.Read(path));
            FileLabel.Text = Path.GetFileName(path);
            Counts.Text = $"{book.Learners.Count} người học";
            Learners.ItemsSource = book.Learners;
            Learners.Visibility = book.Learners.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
            Empty.Visibility = book.Learners.Count > 0 ? Visibility.Collapsed : Visibility.Visible;
            Status.Text = book.Errors.Count == 0 ? "Đã nhập dữ liệu. Có thể xem trước hoặc xuất bản nháp." : "Kiểm tra và sửa lỗi trong Excel trước khi xuất.";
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