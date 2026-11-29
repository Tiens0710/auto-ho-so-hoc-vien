using System.IO;
using System.Windows;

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
        new MainWindow().Show();
    }
}