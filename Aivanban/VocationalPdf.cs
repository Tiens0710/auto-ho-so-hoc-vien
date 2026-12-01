using System.IO;
using System.IO.Compression;
using MigraDoc.DocumentObjectModel;
using MigraDoc.DocumentObjectModel.Tables;
using MigraDoc.Rendering;

namespace CmeDesktop.Aivanban;

internal static class VocationalPdf
{
    internal static Task<T> RunAsync<T>(Func<T> operation)
    {
        var completion = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
        // Use an STA away from the UI thread for WPF's installed-font resolver.
        var thread = new Thread(() =>
        {
            try { completion.SetResult(operation()); }
            catch (Exception exception) { completion.SetException(exception); }
        }) { IsBackground = true };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        return completion.Task;
    }

    internal static byte[] Render(string level, VocationalForm form, VocationalWorkbook book)
    {
        var document = new Document();
        document.Info.Title = form.Title;
        var normal = document.Styles[StyleNames.Normal]!;
        normal.Font.Name = "Arial";
        normal.Font.Size = 9;
        normal.ParagraphFormat.SpaceAfter = 3;
        var parts = VocationalForms.Sections(form, book);
        var section = document.AddSection();
        var wide = parts.Any(p => p.Columns.Length >= 5);
        section.PageSetup.PageFormat = PageFormat.A4;
        section.PageSetup.Orientation = wide ? Orientation.Landscape : Orientation.Portrait;
        section.PageSetup.LeftMargin = Unit.FromCentimeter(1.5);
        section.PageSetup.RightMargin = Unit.FromCentimeter(1.5);
        section.PageSetup.TopMargin = Unit.FromCentimeter(2);
        section.PageSetup.BottomMargin = Unit.FromCentimeter(1.8);

        var header = section.Headers.Primary.AddParagraph($"AIVANBAN  ·  {level}  ·  Mẫu {form.Number:00}");
        header.Format.Font.Color = Colors.DimGray;
        header.Format.Font.Size = 8;
        var footer = section.Footers.Primary.AddParagraph("BẢN NHÁP · Mẫu tham khảo chưa nghiệm thu");
        footer.Format.Font.Size = 8;
        footer.Format.Font.Color = Colors.DimGray;
        footer.AddTab();
        footer.Format.TabStops.AddTabStop(Unit.FromCentimeter(wide ? 26.7 : 18), TabAlignment.Right);
        footer.AddText("Trang ");
        footer.AddPageField();

        var draft = section.AddParagraph("BẢN NHÁP");
        draft.Format.Font.Bold = true;
        draft.Format.Font.Color = Colors.DimGray;
        draft.Format.KeepWithNext = true;
        var title = section.AddParagraph(form.Title);
        title.Format.Font.Size = 17;
        title.Format.Font.Bold = true;
        title.Format.SpaceAfter = 10;
        title.Format.KeepWithNext = true;
        var missing = form.Sheets.Where(sheet => !book.Has(sheet)).ToArray();
        if (missing.Length > 0)
        {
            var pending = section.AddParagraph("Dữ liệu cần bổ sung: " + string.Join(", ", missing) + ".");
            pending.Format.Font.Italic = true;
            pending.Format.SpaceAfter = 7;
        }

        foreach (var part in parts)
        {
            var label = section.AddParagraph(part.Title);
            label.Format.Font.Bold = true;
            label.Format.SpaceBefore = 9;
            label.Format.KeepWithNext = true;
            if (part.Columns.Length == 0 || part.Rows.Length == 0)
            {
                section.AddParagraph("Chưa có dữ liệu.");
                continue;
            }
            AddTable(section, part, wide ? 26.65 : 17.95);
        }

        var renderer = new PdfDocumentRenderer { Document = document };
        renderer.RenderDocument();
        using var stream = new MemoryStream();
        renderer.PdfDocument.Save(stream, closeStream: false);
        return stream.ToArray();
    }

    private static void AddTable(Section section, DossierSection part, double width)
    {
        var table = section.AddTable();
        table.Borders.Width = 0.4;
        table.Borders.Color = Colors.LightGray;
        table.TopPadding = 3;
        table.BottomPadding = 3;
        var weights = part.Columns.Select(column => column switch
        {
            "Mã" => 0.72, "Họ và tên" => 1.64, "Nội dung" => 2.6, _ => 1.0
        }).ToArray();
        for (var i = 0; i < weights.Length; i++)
            table.AddColumn(Unit.FromCentimeter(width * weights[i] / weights.Sum()));
        var header = table.AddRow();
        header.HeadingFormat = true;
        header.Shading.Color = Colors.LightGray;
        header.Format.Font.Bold = true;
        for (var i = 0; i < part.Columns.Length; i++) header.Cells[i].AddParagraph(part.Columns[i]);
        foreach (var values in part.Rows)
        {
            var row = table.AddRow();
            for (var i = 0; i < values.Length; i++) row.Cells[i].AddParagraph(values[i].Replace('\r', ' ').Replace('\n', ' '));
        }
    }

    internal static void ExportArchive(string path, string level, VocationalWorkbook book, IReadOnlyList<VocationalForm> forms)
    {
        if (book.Errors.Count > 0 || book.Learners.Count == 0)
            throw new InvalidOperationException("Sửa lỗi trong danh sách trước khi xuất.");
        if (forms.Count == 0) throw new InvalidOperationException("Chọn ít nhất một biểu mẫu.");
        var temporary = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            using (var archive = ZipFile.Open(temporary, ZipArchiveMode.Create))
            {
                foreach (var form in forms)
                {
                    using var output = archive.CreateEntry($"M{form.Number:00} - {form.Title}.pdf").Open();
                    output.Write(Render(level, form, book));
                }
                using var info = new StreamWriter(archive.CreateEntry("README.txt").Open());
                info.WriteLine($"AIVANBAN · {level} · {book.Learners.Count} người học");
                info.WriteLine("Các biểu mẫu là bản nháp tham khảo. Đối chiếu với mẫu được đơn vị phê duyệt trước khi dùng chính thức.");
                foreach (var form in forms)
                {
                    var missing = form.Sheets.Where(sheet => !book.Has(sheet)).ToArray();
                    if (missing.Length > 0) info.WriteLine($"M{form.Number:00}: thiếu {string.Join(", ", missing)}.");
                }
            }
            File.Move(temporary, path, overwrite: true);
        }
        finally
        {
            if (File.Exists(temporary)) File.Delete(temporary);
        }
    }
}