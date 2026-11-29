using System.IO;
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
    }}