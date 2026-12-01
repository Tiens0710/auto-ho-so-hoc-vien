using System.IO;
using ClosedXML.Excel;
using CmeDesktop.Aivanban;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;

namespace CmeDesktop;

public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        // Headless entry point for checking generated documents with the same engine as the UI.
        if (e.Args is ["--export", var workbook, var directory, var log])
        {
            try
            {
                var course = CourseWorkbook.Read(workbook);
                var folder = ExportService.Export(course, ExportService.Forms, directory, true);
                File.WriteAllText(log, $"{course.Learners.Count} học viên\n{folder}");
                Shutdown(0);
            }
            catch (Exception ex)
            {
                File.WriteAllText(log, ex.ToString());
                Shutdown(1);
            }
            return;
        }
        if (e.Args is ["--template", var output])
        {
            CourseWorkbook.CreateTemplate(output);
            Shutdown(0);
            return;
        }
        if (e.Args is ["--ui-check", var destination])
        {
            var window = new MainWindow();
            window.Show();
            File.WriteAllText(destination, window.Title);
            window.Close();
            Shutdown(0);
            return;
        }
        if (e.Args is ["--capture", var screenshot, var width, var height, var workbookPath])
        {
            Capture(screenshot, int.Parse(width), int.Parse(height), workbookPath);
            return;
        }
        if (e.Args is ["--check-modules", var testWorkbook, var testLog])
        {
            CheckModules(testWorkbook, testLog);
            return;
        }
        new MainWindow().Show();
    }

    private async void Capture(string path, int width, int height, string workbook)
    {
        try
        {
            var window = new MainWindow { Width = width, Height = height, ShowInTaskbar = false, Opacity = 0 };
            window.Show();
            if (workbook != "-") await window.Import(workbook);
            await Dispatcher.InvokeAsync(window.UpdateLayout, DispatcherPriority.ApplicationIdle);
            var content = (FrameworkElement)window.Content;
            var margin = content.Margin;
            var bounds = new Rect(0, 0, content.ActualWidth + margin.Left + margin.Right, content.ActualHeight + margin.Top + margin.Bottom);
            var canvas = new DrawingVisual();
            using (var drawing = canvas.RenderOpen())
            {
                drawing.DrawRectangle(window.Background, null, bounds);
                drawing.DrawRectangle(new VisualBrush(content) { Stretch = Stretch.Fill }, null,
                    new Rect(margin.Left, margin.Top, content.ActualWidth, content.ActualHeight));
            }
            var image = new RenderTargetBitmap((int)Math.Ceiling(bounds.Width), (int)Math.Ceiling(bounds.Height), 96, 96, PixelFormats.Pbgra32);
            image.Render(canvas);
            var encoder = new PngBitmapEncoder();
            encoder.Frames.Add(BitmapFrame.Create(image));
            using var stream = File.Create(path);
            encoder.Save(stream);
            Shutdown(0);
        }
        catch (Exception ex)
        {
            File.WriteAllText(path + ".log", ex.ToString());
            Shutdown(1);
        }
    }
    private async void CheckModules(string workbook, string log)
    {
        var window = new MainWindow { Opacity = 0, ShowInTaskbar = false };
        window.Show();
        try
        {
            await window.Import(workbook);
            var learners = window.People.Items.Count;
            if (learners == 0) throw new InvalidOperationException("CME roster did not load.");
            var folder = Path.GetDirectoryName(Path.GetFullPath(log))!;
            var module = window.SelectAivanban();
            var vocationalPath = Path.Combine(folder, "AIVANBAN-kiem-thu.xlsx");
            VocationalWorkbook.SaveTemplate(vocationalPath);
            using (var fixture = new XLWorkbook(vocationalPath))
            {
                var sheet = fixture.Worksheet("SinhVien");
                for (var i = 2; i <= 28; i++)
                {
                    sheet.Cell(i, 1).Value = i - 1;
                    sheet.Cell(i, 2).Value = "Nguyễn Kiểm Thử";
                    sheet.Cell(i, 3).Value = $"Học viên {i - 1:00}";
                    sheet.Cell(i, 5).Value = "15/11/2004";
                    sheet.Cell(i, 6).Value = "Cần Thơ";
                    sheet.Cell(i, 16).Value = $"TEST{i - 1:000}";
                }
                fixture.Save();
            }
            if (await module.ImportAsync(vocationalPath) != 27)
                throw new InvalidOperationException("AIVANBAN roster did not load.");
            var training = VocationalWorkbook.Read(vocationalPath);
            if (training.Errors.Count != 0) throw new InvalidOperationException(string.Join(", ", training.Errors));
            foreach (var level in VocationalForms.Levels)
            {
                var forms = VocationalForms.For(level);
                if (forms.Length != 11) throw new InvalidOperationException("Unexpected number of forms.");
                var archive = Path.Combine(folder, $"AIVANBAN-{level}.zip");
                VocationalPdf.ExportArchive(archive, level, training, forms);
                using var zip = System.IO.Compression.ZipFile.OpenRead(archive);
                if (zip.Entries.Count(entry => entry.Name.EndsWith(".pdf")) != forms.Length)
                    throw new InvalidOperationException("Unexpected number of PDFs.");
            }
            var form = VocationalForms.For("Trung cấp").Single(f => f.Number == 15);
            var sample = await VocationalPdf.RunAsync(() => VocationalPdf.Render("Trung cấp", form, training));
            var preview = new PdfPreviewWindow(sample, form) { Owner = window, Opacity = 0, ShowInTaskbar = false };
            preview.Show();
            try
            {
                var deadline = DateTime.UtcNow.AddSeconds(12);
                while (preview.PageImage.Source is null && DateTime.UtcNow < deadline) await Task.Delay(100);
                if (preview.PageImage.Source is null) throw new InvalidOperationException(preview.PageLabel.Text);
            }
            finally { preview.Close(); }
            window.SelectCme();
            if (window.People.Items.Count != learners || !ReferenceEquals(window.SelectAivanban(), module))
                throw new InvalidOperationException("Changing module lost the workspace.");
            File.WriteAllText(log, $"PASS: CME ({learners} learners), native AIVANBAN (27 learners), 3 ZIP files, 33 PDFs, native PDF preview.");
                window.Close();
            Shutdown(0);
        }
        catch (Exception exception)
        {
            File.WriteAllText(log, exception.ToString());
            window.Close();
            Shutdown(1);
        }
    }
}