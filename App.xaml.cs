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
        if (e.Args is ["--quick-template", var quickOutput])
        {
            CourseWorkbook.CreateQuickTemplate(quickOutput);
            Shutdown(0);
            return;
        }
        if (e.Args is ["--quick-template-demo", var demoOutput])
        {
            CourseWorkbook.CreateQuickTemplate(demoOutput, demo: true);
            Shutdown(0);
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
        if (e.Args is ["--capture-aivanban", var imagePath, var w, var h, var inputPath])
        {
            Capture(imagePath, int.Parse(w), int.Parse(h), inputPath, true);
            return;
        }
        if (e.Args is ["--check-modules", var testWorkbook, var testLog])
        {
            CheckModules(testWorkbook, testLog);
            return;
        }
        new MainWindow().Show();
    }

    private async void Capture(string path, int width, int height, string workbook, bool showAivanban = false)
    {
        try
        {
            var window = new MainWindow { Width = width, Height = height, ShowInTaskbar = false, Opacity = 0 };
            window.Show();
            if (showAivanban)
            {
                var settings = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(path))!, "preview-preferences.json");
                var view = window.SelectAivanban(settings);
                if (workbook != "-") await view.ImportAsync(workbook);
            }
            else if (workbook != "-") await window.Import(workbook);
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
            if (window.SchoolLogo.Source is null || window.Icon is null)
                throw new InvalidOperationException("Packaged app branding was not loaded.");
            var learners = window.People.Items.Count;
            if (learners == 0) throw new InvalidOperationException("CME roster did not load.");
            var folder = Path.GetDirectoryName(Path.GetFullPath(log))!;
            var settings = Path.Combine(folder, "test-preferences.json");
            File.WriteAllText(settings, """{"Level":"Sơ cấp","Presets":{"Sơ cấp":[1,9]}}""");
            var module = window.SelectAivanban(settings);
            if ((string)module.Level.SelectedItem != "Sơ cấp" || module.Forms.SelectedItems.Count != 2)
                throw new InvalidOperationException("Saved AIVANBAN selection was not restored.");
            module.Forms.SelectAll();
            var reopened = new AivanbanView(settings);
            if (reopened.Forms.SelectedItems.Count != 11)
                throw new InvalidOperationException("Updated AIVANBAN selection was not saved.");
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
            if (!module.Export.IsEnabled || !Equals(module.Export.Content, "Xuất cả bộ ZIP"))
                throw new InvalidOperationException("Valid Excel did not enable the full archive action.");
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
            var columns = new ExcelColumns(Path.Combine(folder, "excel-column-mappings.json"));
            var customPath = Path.Combine(folder, "AIVANBAN-tieu-de-khac.xlsx");
            using (var custom = new XLWorkbook())
            {
                var sheet = custom.AddWorksheet("Danh sách");
                sheet.Cell("A1").Value = "Mã nội bộ";
                sheet.Cell("B1").Value = "Tên đầy đủ";
                sheet.Cell("C1").Value = "Sinh ngày";
                sheet.Cell("A2").Value = "TEST-01";
                sheet.Cell("B2").Value = "Học viên kiểm thử";
                sheet.Cell("C2").Value = "15/11/2004";
                custom.SaveAs(customPath);
            }
            var layout = VocationalWorkbook.Inspect(customPath).First();
            if (layout.Recognized) throw new InvalidOperationException("Unexpected automatic custom header match.");
            var mapping = new Dictionary<string, int> { ["TT"] = 1, ["Họ và tên"] = 2, ["Ngày sinh"] = 3 };
            if (!columns.Save(layout, mapping)) throw new InvalidOperationException("Could not save mapping.");
            var nextFile = Path.Combine(folder, "AIVANBAN-tieu-de-khac-lop-2.xlsx");
            File.Copy(customPath, nextFile, overwrite: true);
            if (await module.ImportAsync(nextFile) != 1 || !module.Export.IsEnabled)
                throw new InvalidOperationException("Custom mapping was not applied to the next workbook.");
            window.SelectCme();
            if (window.People.Items.Count != learners || !ReferenceEquals(window.SelectAivanban(), module))
                throw new InvalidOperationException("Changing module lost the workspace.");
            window.SelectCme();
            var threeSheets = Path.Combine(folder, "CME-ba-sheet.xlsx");
            CourseWorkbook.CreateQuickTemplate(threeSheets);
            using (var fixture = new XLWorkbook(threeSheets))
            {
                if (fixture.Worksheets.Count != 3) throw new InvalidOperationException("CME should have three sheets.");
                var info = fixture.Worksheet("Thông tin lớp");
                info.Cell("B2").Value = "Giữ thông tin khi nhập danh sách";
                info.Cell("B3").Value = new DateTime(2026, 11, 4);
                info.Cell("F2").Value = "TEST-01";
                fixture.Save();
            }
            var savedCourse = CourseWorkbook.Read(threeSheets);
            if (savedCourse.Get("Scale") != "10" || savedCourse.Get("StudyDate") != "04/11/2026"
                || savedCourse.Members.Count != 8 || savedCourse.Document("admission-council").Number != "TEST-01")
                throw new InvalidOperationException("CME template metadata failed to import.");
            await window.Import(threeSheets);
            await window.Import(vocationalPath, learnersOnly: true);
            if (window.People.Items.Count != 27 || window.People.Items[0] is not Learner { Name: "Nguyễn Kiểm Thử Học viên 01" }
                || window.SourceName.Text != Path.GetFileName(threeSheets))
                throw new InvalidOperationException("Separate roster import failed.");
            await window.Import(customPath, learnersOnly: true);
            if (window.People.Items.Count != 27)
                throw new InvalidOperationException("An incompatible roster replaced the current learners.");
            File.WriteAllText(log, $"PASS: CME ({learners} learners), native AIVANBAN (27 learners), saved selections, remembered Excel columns, quick export button, 3 ZIP files, 33 PDFs, native PDF preview.");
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
