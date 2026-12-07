using System.Collections.ObjectModel;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Microsoft.Win32;

namespace CmeDesktop.Omr;

public partial class OmrView : UserControl
{
    private readonly ObservableCollection<OmrPaper> papers = [];
    private OmrExam? exam;
    private bool busy;
    private double previewZoom = 1;
    private static readonly HashSet<string> ImageTypes = new(StringComparer.OrdinalIgnoreCase)
        { ".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff" };

    public OmrView()
    {
        InitializeComponent();
        Papers.ItemsSource = papers;
        Refresh();
        RefreshSelection();
    }

    private static SaveFileDialog SaveDialog(string name, string type) => new()
    {
        FileName = name, DefaultExt = type, Filter = type == ".pdf" ? "PDF (*.pdf)|*.pdf" : "Excel (*.xlsx)|*.xlsx"
    };

    private void OnSheet(object sender, RoutedEventArgs e)
    {
        var dialog = SaveDialog("Phieu-tra-loi-trac-nghiem-MTPC.pdf", ".pdf");
        if (dialog.ShowDialog(Window.GetWindow(this)) != true) return;
        try
        {
            var resource = Application.GetResourceStream(new Uri("/Samples/OMR/Phieu-tra-loi-trac-nghiem-MTPC-80-cau.pdf", UriKind.Relative))
                ?? throw new IOException("Không tìm thấy PDF mẫu.");
            using var input = resource.Stream;
            using var output = File.Create(dialog.FileName);
            input.CopyTo(output);
            Notice.Text = "Đã lưu phiếu PDF. In A4 dọc ở kích thước thực (100%).";
        }
        catch (Exception ex) { Notice.Text = "Không lưu được phiếu. " + ex.Message; }
    }

    private void OnTemplate(object sender, RoutedEventArgs e)
    {
        var dialog = SaveDialog("Mau-dap-an-MTPC.xlsx", ".xlsx");
        if (dialog.ShowDialog(Window.GetWindow(this)) != true) return;
        try
        {
            OmrExam.CreateTemplate(dialog.FileName);
            Notice.Text = "Đã lưu mẫu Excel đáp án.";
        }
        catch (Exception ex) { Notice.Text = "Không lưu được mẫu. " + ex.Message; }
    }

    private async void OnImport(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog { Filter = "Excel đáp án (*.xlsx)|*.xlsx" };
        if (dialog.ShowDialog(Window.GetWindow(this)) != true) return;
        SetBusy(true);
        try
        {
            exam = await Task.Run(() => OmrExam.Import(dialog.FileName));
            var roster = exam.Students.Count > 0 ? $" · {exam.Students.Count} học viên" : "";
            ExamInfo.Text = $"{Path.GetFileName(dialog.FileName)} · {exam.Keys.Count} mã đề{roster}";
            Notice.Text = "Đã nạp đáp án.";
        }
        catch (Exception ex) { Notice.Text = "Không nạp được đáp án. " + ex.Message; }
        finally { SetBusy(false); Regrade(); }
    }

    private async void OnAdd(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog
        {
            Filter = "Ảnh phiếu (*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff)|*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff",
            Multiselect = true
        };
        if (dialog.ShowDialog(Window.GetWindow(this)) == true) await AddImages(dialog.FileNames);
    }

    private async void OnAddFolder(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFolderDialog { Title = "Chọn thư mục chứa ảnh phiếu" };
        if (dialog.ShowDialog(Window.GetWindow(this)) == true)
            await AddImages(ExpandPath(dialog.FolderName));
    }

    private void OnDragOver(object sender, DragEventArgs e)
    {
        e.Effects = !busy && DropRoots(e).Any(IsSupportedDropRoot) && (e.AllowedEffects & DragDropEffects.Copy) != 0
            ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private async void OnDrop(object sender, DragEventArgs e)
    {
        e.Handled = true;
        if ((e.AllowedEffects & DragDropEffects.Copy) != 0)
            await AddImages(DropRoots(e).SelectMany(ExpandPath));
    }

    private static string[] DropRoots(DragEventArgs e) =>
        e.Data.GetData(DataFormats.FileDrop) as string[] ?? [];

    private static bool IsSupportedDropRoot(string path) => Directory.Exists(path)
        || File.Exists(path) && ImageTypes.Contains(Path.GetExtension(path));

    private static IEnumerable<string> ExpandPath(string path)
    {
        if (File.Exists(path)) return ImageTypes.Contains(Path.GetExtension(path)) ? [path] : [];
        if (!Directory.Exists(path)) return [];

        try
        {
            var options = new EnumerationOptions
            {
                RecurseSubdirectories = true,
                IgnoreInaccessible = true,
                AttributesToSkip = FileAttributes.ReparsePoint
            };
            return Directory.EnumerateFiles(path, "*", options)
                .Where(file => ImageTypes.Contains(Path.GetExtension(file))).ToArray();
        }
        catch (IOException) { return []; }
        catch (UnauthorizedAccessException) { return []; }
    }

    private async Task AddImages(IEnumerable<string> files)
    {
        if (busy) return;
        var selectedFiles = files.Where(path => ImageTypes.Contains(Path.GetExtension(path))).ToArray();
        if (selectedFiles.Length == 0)
        {
            Notice.Text = "Không tìm thấy ảnh phiếu JPG, PNG, BMP hoặc TIFF trong lựa chọn này.";
            return;
        }
        var known = papers.Select(paper => paper.Path).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var pending = selectedFiles.Where(known.Add).ToArray();
        if (pending.Length == 0)
        {
            Notice.Text = "Các ảnh đã chọn có trong danh sách.";
            return;
        }

        SetBusy(true);
        try
        {
            var unread = 0;
            for (var index = 0; index < pending.Length; index++)
            {
                Notice.Text = $"Đang căn ảnh và đọc ô tô {index + 1}/{pending.Length}…";
                var path = pending[index];
                var paper = await Task.Run(() =>
                {
                    try { return new OmrPaper(path, OmrReader.Read(path)); }
                    catch (InvalidDataException ex) { return new OmrPaper(path, null, ex.Message); }
                    catch (Exception) { return new OmrPaper(path, null, "Không mở được ảnh. Thử lưu lại dưới dạng JPG hoặc PNG."); }
                });
                papers.Add(paper);
                if (!paper.CanCorrect) unread++;
                ListEmpty.Visibility = Visibility.Collapsed;
            }
            Papers.SelectedItem ??= papers[0];
            Notice.Text = $"Đã xử lý {pending.Length} ảnh · {unread} ảnh chưa đọc được.";
        }
        finally { SetBusy(false); Regrade(); }
    }

    private TextBox[] AnswerInputs => [Answers1, Answers2, Answers3, Answers4, Answers5, Answers6, Answers7, Answers8];

    private void OnSelect(object sender, SelectionChangedEventArgs e)
    {
        previewZoom = 1;
        PaperTabs.SelectedItem = PreviewTab;
        RefreshSelection();
    }

    private void OnMarksChanged(object sender, RoutedEventArgs e)
    {
        if (IsInitialized && Preview is not null) RefreshPreview(Papers.SelectedItem as OmrPaper);
    }

    private void RefreshSelection()
    {
        var selected = Papers.SelectedItem as OmrPaper;
        Review.Visibility = selected is { CanCorrect: true } ? Visibility.Visible : Visibility.Collapsed;
        StudentId.Text = selected?.StudentId ?? "";
        FormCode.Text = selected?.FormCode ?? "";
        var groups = selected?.Answers.Chunk(10).Select(group => new string(group)).ToArray() ?? [];
        Answers5Group.Visibility = Answers6Group.Visibility = Answers7Group.Visibility = Answers8Group.Visibility =
            groups.Length > 4 ? Visibility.Visible : Visibility.Collapsed;
        var inputs = AnswerInputs;
        for (var i = 0; i < inputs.Length; i++)
            inputs[i].Text = i < groups.Length ? groups[i] : "";
        RefreshDetail();
    }

    private void RefreshPreview(OmrPaper? selected)
    {
        var hasPhoto = selected?.Preview is not null;
        var key = selected is null ? null : exam?.Keys.GetValueOrDefault(selected.FormCode);
        Preview.Source = ShowMarks.IsChecked == true && selected is not null
            ? OmrComparison.Draw(selected, key) : selected?.Preview;
        PreviewTools.Visibility = hasPhoto ? Visibility.Visible : Visibility.Collapsed;
        ZoomTools.Visibility = hasPhoto ? Visibility.Visible : Visibility.Collapsed;
        KeyLegend.Visibility = key is not null && key.Length == selected?.Answers.Length ? Visibility.Visible : Visibility.Collapsed;
        PreviewEmpty.Visibility = hasPhoto ? Visibility.Collapsed : Visibility.Visible;
        PreviewEmpty.Text = selected is null ? "Chọn một bài trong danh sách để xem phiếu." : selected.Status;
        ZoomButton.IsEnabled = hasPhoto;
        UpdatePreviewZoom();
    }

    private void OnZoomIn(object sender, RoutedEventArgs e) => SetPreviewZoom(previewZoom * 1.25);

    private void OnZoomOut(object sender, RoutedEventArgs e) => SetPreviewZoom(previewZoom / 1.25);

    private void OnZoomFit(object sender, RoutedEventArgs e) => SetPreviewZoom(1);

    private void OnPreviewWheel(object sender, MouseWheelEventArgs e)
    {
        if ((Keyboard.Modifiers & ModifierKeys.Control) == 0) return;
        SetPreviewZoom(e.Delta > 0 ? previewZoom * 1.15 : previewZoom / 1.15);
        e.Handled = true;
    }

    private void OnPreviewViewportChanged(object sender, SizeChangedEventArgs e) => UpdatePreviewZoom();

    private void SetPreviewZoom(double value)
    {
        previewZoom = Math.Clamp(value, 0.5, 4.0);
        UpdatePreviewZoom(centerAfterLayout: true);
    }

    private void UpdatePreviewZoom(bool centerAfterLayout = false)
    {
        var source = Preview.Source;
        var viewportWidth = PreviewScroll.ViewportWidth;
        var viewportHeight = PreviewScroll.ViewportHeight;
        if (source is null || source.Width <= 0 || source.Height <= 0 || viewportWidth <= 0 || viewportHeight <= 0)
        {
            ZoomPercent.Text = $"{previewZoom:P0}";
            ZoomInButton.IsEnabled = ZoomOutButton.IsEnabled = ZoomFitButton.IsEnabled = Preview.Source is not null;
            if (source is null) Preview.Width = Preview.Height = double.NaN;
            return;
        }

        var fit = Math.Min(viewportWidth / source.Width, viewportHeight / source.Height);
        Preview.Width = source.Width * fit * previewZoom;
        Preview.Height = source.Height * fit * previewZoom;
        ZoomPercent.Text = $"{previewZoom:P0}";
        ZoomInButton.IsEnabled = previewZoom < 4.0;
        ZoomOutButton.IsEnabled = previewZoom > 0.5;
        ZoomFitButton.IsEnabled = Math.Abs(previewZoom - 1) > 0.001;

        if (centerAfterLayout)
            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, new Action(() =>
            {
                PreviewScroll.ScrollToHorizontalOffset(Math.Max(0, (PreviewScroll.ExtentWidth - PreviewScroll.ViewportWidth) / 2));
                PreviewScroll.ScrollToVerticalOffset(Math.Max(0, (PreviewScroll.ExtentHeight - PreviewScroll.ViewportHeight) / 2));
            }));
    }

    private void RefreshDetail()
    {
        var selected = Papers.SelectedItem as OmrPaper;
        RefreshPreview(selected);
        PaperTitle.Text = selected switch
        {
            { StudentName.Length: > 0 } => selected.StudentName,
            { StudentId.Length: > 0 } => $"SBD {selected.StudentId}",
            _ => "Phiếu trả lời"
        };
        PaperInfo.Text = selected is null ? "Phiếu MTPC · Thang điểm 10"
            : string.Join(" · ", new[] { selected.FormCode.Length > 0 ? $"Mã đề {selected.FormCode}" : "", selected.Status }
                .Where(value => value.Length != 0));
        ScoreBadge.Text = selected?.Score is { } score ? $"{score:0.00}/10" : "";
        ScoreSurface.Visibility = selected?.Score is not null ? Visibility.Visible : Visibility.Collapsed;
        RemoveButton.IsEnabled = !busy && selected is not null;
        Review.IsEnabled = !busy;
    }

    private void OnSave(object sender, RoutedEventArgs e)
    {
        if (busy || Papers.SelectedItem is not OmrPaper { CanCorrect: true } paper) return;
        var groups = AnswerInputs.Take(paper.Answers.Length / 10).Select(input => OmrExam.NormalizeAnswers(input.Text)).ToArray();
        var answers = string.Concat(groups);
        if (!OmrExam.IsCode(StudentId.Text.Trim(), 6) || !OmrExam.IsCode(FormCode.Text.Trim(), 3)
            || groups.Any(group => group.Length != 10) || answers.Any(c => !"ABCD-?".Contains(c)))
        {
            Notice.Text = "Nhập số báo danh 6 số, mã đề 3 số và 10 ký tự A–D, - hoặc ? trong mỗi nhóm.";
            return;
        }
        paper.StudentId = StudentId.Text.Trim();
        paper.FormCode = FormCode.Text.Trim();
        paper.Answers = answers;
        Regrade();
        PaperTabs.SelectedItem = PreviewTab;
        Notice.Text = "Đã lưu thay đổi cho " + paper.FileName + ".";
    }

    private void OnRemove(object sender, RoutedEventArgs e)
    {
        if (busy || Papers.SelectedItem is not OmrPaper paper) return;
        var index = Papers.SelectedIndex;
        papers.Remove(paper);
        if (papers.Count > 0) Papers.SelectedIndex = Math.Min(index, papers.Count - 1);
        Regrade();
        Notice.Text = "Đã bỏ ảnh khỏi bảng chấm.";
    }

    private void OnZoom(object sender, RoutedEventArgs e)
    {
        if (Papers.SelectedItem is not OmrPaper { Preview: { } preview } paper) return;
        var key = exam?.Keys.GetValueOrDefault(paper.FormCode);
        if (key?.Length != paper.Answers.Length) key = null;
        var comparison = OmrComparison.Draw(paper, key);
        var image = new Image
        {
            Source = comparison, Width = 630, Stretch = Stretch.Uniform, HorizontalAlignment = HorizontalAlignment.Center
        };
        var toggle = new CheckBox { Content = "Hiện dấu đối chiếu", IsChecked = true, Margin = new Thickness(0, 8, 0, 0) };
        toggle.Checked += (_, _) => image.Source = comparison;
        toggle.Unchecked += (_, _) => image.Source = preview;
        var info = new WrapPanel { Margin = new Thickness(0, 6, 0, 0) };
        if (key is not null)
        {
            AddLegend("Vòng xanh · Đáp án đúng", "#257636");
            AddLegend("Vòng đỏ · Ô tô sai", "#B02825");
        }
        else AddLegend("Chưa có đáp án cho mã đề này", "#50665E");
        AddLegend("Khung nét đứt · Cần kiểm tra", "#8B5600");
        var header = new StackPanel { Margin = new Thickness(15, 12, 15, 9) };
        var score = paper.Score is { } value ? $"  ·  {paper.Correct} câu đúng  ·  {value:0.00}/10 điểm" : "";
        header.Children.Add(new TextBlock
        {
            Text = $"SBD {paper.StudentId}  ·  Mã đề {paper.FormCode}{score}",
            FontWeight = FontWeights.SemiBold, FontSize = 15, TextWrapping = TextWrapping.Wrap
        });
        header.Children.Add(info);
        header.Children.Add(toggle);
        var content = new DockPanel();
        DockPanel.SetDock(header, Dock.Top);
        content.Children.Add(header);
        content.Children.Add(new ScrollViewer { Content = image, VerticalScrollBarVisibility = ScrollBarVisibility.Auto });
        var window = new Window
        {
            Title = "Đối chiếu phiếu · " + paper.FileName, Owner = Window.GetWindow(this), Width = 720, Height = 820,
            MinWidth = 660, WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Background = (Brush)FindResource("Paper"), Content = content
        };
        window.ShowDialog();

        void AddLegend(string text, string color) => info.Children.Add(new TextBlock
        {
            Text = text, Foreground = (Brush)new BrushConverter().ConvertFromString(color)!,
            Margin = new Thickness(0, 0, 16, 0)
        });
    }

    private void OnExport(object sender, RoutedEventArgs e)
    {
        var graded = papers.Where(paper => paper.Score.HasValue).ToArray();
        if (busy || graded.Length == 0) return;
        var dialog = SaveDialog("Bang-diem-trac-nghiem-MTPC.xlsx", ".xlsx");
        if (dialog.ShowDialog(Window.GetWindow(this)) != true) return;
        try
        {
            OmrExam.Export(dialog.FileName, graded);
            Notice.Text = $"Đã xuất {graded.Length} bài đã chấm. {papers.Count - graded.Length} bài chưa xuất.";
        }
        catch (Exception ex) { Notice.Text = "Không xuất được Excel. " + ex.Message; }
    }

    private void SetBusy(bool value)
    {
        busy = value;
        Refresh();
        RefreshDetail();
    }

    private void Regrade()
    {
        var duplicates = papers.Where(paper => OmrExam.IsCode(paper.StudentId, 6))
            .GroupBy(paper => paper.StudentId).Where(group => group.Count() > 1)
            .Select(group => group.Key).ToHashSet();
        foreach (var paper in papers) paper.Grade(exam, duplicates.Contains(paper.StudentId));
        Refresh();
        RefreshDetail();
    }

    private void Refresh()
    {
        var scored = papers.Count(paper => paper.Score.HasValue);
        Summary.Text = papers.Count == 0 ? "Chưa có bài thi" : $"Đã chấm {scored}/{papers.Count} bài";
        ListEmpty.Visibility = papers.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        AddButton.IsEnabled = !busy;
        AddFolderButton.IsEnabled = !busy;
        ImportButton.IsEnabled = !busy;
        ExportButton.IsEnabled = !busy && scored > 0;
    }
}
