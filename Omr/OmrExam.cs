using System.IO;
using ClosedXML.Excel;

namespace CmeDesktop.Omr;

internal sealed record OmrExam(Dictionary<string, string> Keys, Dictionary<string, string> Students)
{
    internal static string NormalizeAnswers(string value) =>
        new(value.ToUpperInvariant().Where(c => !char.IsWhiteSpace(c)).ToArray());

    internal static bool IsCode(string value, int length) =>
        value.Length == length && value.All(char.IsAsciiDigit);

    public static OmrExam Import(string path)
    {
        using var book = new XLWorkbook(path);
        if (!book.TryGetWorksheet("Đáp án", out var sheet))
            throw new InvalidDataException("Thiếu sheet Đáp án. Hãy dùng mẫu Excel trong ứng dụng.");
        var keys = new Dictionary<string, string>();
        foreach (var row in sheet.RowsUsed().Where(r => r.RowNumber() > 1))
        {
            var code = ReadCode(row.Cell(1), 3);
            var answers = NormalizeAnswers(row.Cell(2).GetString());
            if (code.Length == 0 && answers.Length == 0) continue;
            if (!IsCode(code, 3) || answers.Length is not (40 or 80) || answers.Any(c => c is not ('A' or 'B' or 'C' or 'D')))
                throw new InvalidDataException($"Sheet Đáp án, dòng {row.RowNumber()}: cần mã đề 3 số và đủ số đáp án A–D theo mẫu phiếu (40 hoặc 80).");
            if (!keys.TryAdd(code, answers))
                throw new InvalidDataException($"Mã đề {code} bị trùng trong sheet Đáp án.");
        }
        if (keys.Count == 0) throw new InvalidDataException("Chưa có đáp án nào trong Excel.");
        var students = new Dictionary<string, string>();
        if (book.TryGetWorksheet("Học viên", out var roster))
            foreach (var row in roster.RowsUsed().Where(r => r.RowNumber() > 1))
            {
                var id = ReadCode(row.Cell(1), 6);
                var name = row.Cell(2).GetString().Trim();
                if (id.Length == 0 && name.Length == 0) continue;
                if (!IsCode(id, 6) || name.Length == 0)
                    throw new InvalidDataException($"Sheet Học viên, dòng {row.RowNumber()}: cần số báo danh 6 số và họ tên.");
                if (!students.TryAdd(id, name))
                    throw new InvalidDataException($"Số báo danh {id} bị trùng trong sheet Học viên.");
            }
        return new OmrExam(keys, students);
    }

    private static string ReadCode(IXLCell cell, int length)
    {
        var text = cell.GetString().Trim();
        return text.Length > 0 && text.Length <= length && text.All(char.IsAsciiDigit)
            ? text.PadLeft(length, '0') : text;
    }

    public static void CreateTemplate(string path)
    {
        using var book = new XLWorkbook();
        var key = book.AddWorksheet("Đáp án");
        Header(key, "Mã đề", "Đáp án theo thứ tự câu");
        key.Column(1).Width = 14;
        key.Column(2).Width = 65;
        key.Column(1).Style.NumberFormat.Format = "@";
        key.Cell("D2").Value = "Mỗi mã đề một dòng. Nhập các đáp án A–D vào một ô theo đúng số câu của phiếu. Có thể thêm khoảng trắng.";
        var roster = book.AddWorksheet("Học viên");
        Header(roster, "Số báo danh", "Họ và tên");
        roster.Column(1).Width = 19;
        roster.Column(2).Width = 35;
        roster.Column(1).Style.NumberFormat.Format = "@";
        roster.Cell("D2").Value = "Điền danh sách nếu muốn tra họ tên theo số báo danh.";
        book.SaveAs(path);
    }

    public static void Export(string path, IEnumerable<OmrPaper> papers)
    {
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Bảng điểm");
        Header(sheet, "Số báo danh", "Họ và tên", "Mã đề", "Số câu đúng", "Bỏ trống", "Điểm", "Tệp ảnh", "Đáp án đọc được");
        var row = 2;
        foreach (var paper in papers)
        {
            sheet.Cell(row, 1).Value = paper.StudentId;
            sheet.Cell(row, 2).Value = paper.StudentName;
            sheet.Cell(row, 3).Value = paper.FormCode;
            sheet.Cell(row, 4).Value = paper.Correct!.Value;
            sheet.Cell(row, 5).Value = paper.Answers.Count(c => c == '-');
            sheet.Cell(row, 6).Value = paper.Score!.Value;
            sheet.Cell(row, 7).Value = paper.FileName;
            sheet.Cell(row++, 8).Value = paper.Answers;
        }
        sheet.Column(6).Style.NumberFormat.Format = "0.00";
        sheet.Columns(1, 8).AdjustToContents(1, row - 1, 11, 48);
        sheet.Range(1, 1, row - 1, 8).SetAutoFilter();
        book.SaveAs(path);
    }

    private static void Header(IXLWorksheet sheet, params string[] names)
    {
        for (var i = 0; i < names.Length; i++) sheet.Cell(1, i + 1).Value = names[i];
        var header = sheet.Range(1, 1, 1, names.Length);
        header.Style.Fill.BackgroundColor = XLColor.FromHtml("#E4EFE8");
        header.Style.Font.Bold = true;
        sheet.SheetView.FreezeRows(1);
    }
}
