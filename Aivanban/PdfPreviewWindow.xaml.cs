using System.IO;
using System.Windows;
using System.Windows.Media.Imaging;
using Microsoft.Win32;
using Windows.Data.Pdf;
using Windows.Storage.Streams;

namespace CmeDesktop.Aivanban;

public partial class PdfPreviewWindow : Window
{
    private readonly byte[] bytes;
    private readonly VocationalForm form;
    private PdfDocument? document;
    private InMemoryRandomAccessStream? source;
    private uint current;
    private bool closed;

    internal PdfPreviewWindow(byte[] bytes, VocationalForm form)
    {
        this.bytes = bytes;
        this.form = form;
        InitializeComponent();
        Title = form.Label;
        Loaded += OnLoad;
    }

    private async void OnLoad(object sender, RoutedEventArgs e)
    {
        Loaded -= OnLoad;
        try
        {
            source = new InMemoryRandomAccessStream();
            using (var writer = new DataWriter(source))
            {
                writer.WriteBytes(bytes);
                await writer.StoreAsync();
                writer.DetachStream();
            }
            source.Seek(0);
            document = await PdfDocument.LoadFromStreamAsync(source);
            if (!closed) await ShowPage(0);
        }
        catch (Exception ex) when (!closed) { PageLabel.Text = "Không mở được PDF. " + ex.Message; }
        catch (Exception) when (closed) { }
    }

    private async void OnPrevious(object sender, RoutedEventArgs e)
    {
        if (current > 0) await ShowPage(current - 1);
    }

    private async void OnNext(object sender, RoutedEventArgs e) => await ShowPage(current + 1);

    private async Task ShowPage(uint index)
    {
        if (document is null || index >= document.PageCount || closed) return;
        Previous.IsEnabled = Next.IsEnabled = false;
        try
        {
            using var page = document.GetPage(index);
            using var rendered = new InMemoryRandomAccessStream();
            await page.RenderToStreamAsync(rendered, new PdfPageRenderOptions { DestinationWidth = 1300 });
            if (closed) return;
            rendered.Seek(0);
            using var reader = new DataReader(rendered);
            var size = (uint)rendered.Size;
            await reader.LoadAsync(size);
            var image = new byte[size];
            reader.ReadBytes(image);
            using var png = new MemoryStream(image);
            var bitmap = new BitmapImage();
            bitmap.BeginInit();
            bitmap.CacheOption = BitmapCacheOption.OnLoad;
            bitmap.StreamSource = png;
            bitmap.EndInit();
            PageImage.Source = bitmap;
            current = index;
            PageLabel.Text = $"Trang {index + 1} / {document.PageCount}";
        }
        catch (Exception ex) when (!closed) { PageLabel.Text = "Không hiển thị được trang. " + ex.Message; }
        catch (Exception) when (closed) { }
        finally
        {
            if (!closed)
            {
                Previous.IsEnabled = current > 0;
                Next.IsEnabled = current + 1 < document.PageCount;
            }
        }
    }

    private void OnSave(object sender, RoutedEventArgs e)
    {
        var dialog = new SaveFileDialog { FileName = $"M{form.Number:00} - {form.Title}.pdf", Filter = "PDF (*.pdf)|*.pdf" };
        if (dialog.ShowDialog(this) != true) return;
        try { File.WriteAllBytes(dialog.FileName, bytes); }
        catch (Exception ex) { PageLabel.Text = "Không lưu được PDF. " + ex.Message; }
    }

    protected override void OnClosed(EventArgs e)
    {
        closed = true;
        source?.Dispose();
        base.OnClosed(e);
    }
}