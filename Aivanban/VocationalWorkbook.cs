using System.Globalization;
using System.IO;
using ClosedXML.Excel;

namespace CmeDesktop.Aivanban;

internal record VocationalLearner(int Row, string Code, string Name, string Birth, string Gender,
    string Birthplace, string Class, string Course, string Major, string Phone, string Diploma, string DiplomaDate,
    string Register, string Graduation, string Classification, string Score);

internal record WorkbookTable(string Name, string[] Columns, string[][] Rows);

internal sealed class VocationalWorkbook
{
    internal List<VocationalLearner> Learners { get; } = [];
    internal List<string> Errors { get; } = [];
    internal Dictionary<string, WorkbookTable> Tables { get; } = new(StringComparer.Ordinal);
    internal static readonly string[] LearnerHeaders =
    [
        "TT", "Họ đệm", "Tên", "Giới tính", "Ngày sinh", "Nơi sinh", "Số CCCD", "Ngày cấp", "Số điện thoại",
        "Dân tộc", "Tôn giáo", "Quốc tịch", "Ngày nhập học", "Ngày tốt nghiệp", "Xếp loại", "Số hiệu văn bằng",
        "Ngày cấp văn bằng", "Số vào sổ cấp bằng", "Địa chỉ liên hệ", "Điểm thi lý thuyết", "Điểm thi thực hành", "ĐTKKH"
    ];

    internal static readonly CultureInfo Culture = CultureInfo.GetCultureInfo("vi-VN");
    internal static string Key(string text) => new(CourseWorkbook.Normalize(text).Where(char.IsLetterOrDigit).ToArray());

    internal static ExcelLayout[] Inspect(string path)
    {
        CheckFile(path);
        using var book = new XLWorkbook(path);
        return book.Worksheets.SelectMany(sheet => sheet.RowsUsed().Take(12).Select(row =>
        {
            var count = row.LastCellUsed()?.Address.ColumnNumber ?? 0;
            return new ExcelLayout(sheet.Name, row.RowNumber(),
                Enumerable.Range(1, count).Select(c => Display(row.Cell(c))).ToArray(), false);
        })).Where(layout => layout.Columns.Count(c => c.Length > 0) >= 2)
            .Select(layout => layout with { Recognized = ExcelColumns.Complete(ExcelColumns.Suggest(layout)) })
            .OrderByDescending(layout => layout.Recognized)
            .ThenByDescending(layout => Key(layout.Sheet) is "sinhvien" or "hocvien" or "hocsinh")
            .ToArray();
    }

    internal static VocationalWorkbook Read(string path, ExcelLayout? layout = null, IReadOnlyDictionary<string, int>? overrides = null)
    {
        CheckFile(path);
        using var book = new XLWorkbook(path);
        var result = new VocationalWorkbook();
        var learnerSheet = layout is null ? book.Worksheets.FirstOrDefault(s => Key(s.Name) is "sinhvien" or "hocvien" or "hocsinh") : book.Worksheet(layout.Sheet);
        if (learnerSheet is null)
        {
            learnerSheet = book.Worksheets.FirstOrDefault(s => FindLearnerHeader(s) is not null);
        }
        if (learnerSheet is null || (layout is null ? FindLearnerHeader(learnerSheet) : learnerSheet.Row(layout.HeaderRow)) is not { } header)
            throw new InvalidDataException("Không tìm thấy bảng người học. Cần cột TT hoặc MSSV và cột Họ và tên hoặc cặp Họ đệm, Tên.");

        var table = ReadTable(learnerSheet, header);
        if (layout is not null && !layout.Columns.SequenceEqual(table.Columns))
            throw new InvalidDataException("Tiêu đề Excel đã thay đổi. Hãy chọn lại tệp để ghép cột.");
        foreach (var sheet in book.Worksheets.Where(s => s != learnerSheet))
            if (sheet.FirstRowUsed() is { } first) result.Tables.TryAdd(Key(sheet.Name), ReadTable(sheet, first));
        result.Tables["sinhvien"] = table;

        var byHeader = new Dictionary<string, int>();
        for (var i = 0; i < table.Columns.Length; i++) byHeader.TryAdd(Key(table.Columns[i]), i);
        var codes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var row in learnerSheet.RowsUsed().Where(r => r.RowNumber() > header.RowNumber()))
        {
            if (!row.CellsUsed().Any(c => !string.IsNullOrWhiteSpace(c.GetFormattedString()))) continue;
            string Read(params string[] names)
            {
                if (overrides is not null && overrides.TryGetValue(names[0], out var column))
                    return column > 0 ? Display(row.Cell(column)) : "";
                foreach (var alias in names)
                    if (byHeader.TryGetValue(Key(alias), out var index))
                        return Display(row.Cell(index + 1));
                return "";
            }
            var code = Read("TT", "STT", "Số TT", "MSSV", "Mã sinh viên", "Mã học sinh", "Mã SV", "Mã học viên", "Student ID");
            var name = Read("Họ và tên", "Họ tên", "Tên sinh viên", "Tên học sinh", "Full name");
            if (name.Length == 0) name = $"{Read("Họ đệm")} {Read("Tên")}".Trim();
            var birth = DateValue(Read("Ngày sinh", "Date of birth", "DOB"));
            var number = row.RowNumber();
            if (code.Length == 0) result.Errors.Add($"Dòng {number} · thiếu mã người học.");
            else if (!codes.Add(code)) result.Errors.Add($"Dòng {number} · trùng mã {code}.");
            if (name.Length == 0) result.Errors.Add($"Dòng {number} · thiếu họ và tên.");
            if (!DateTime.TryParse(birth, Culture, DateTimeStyles.None, out _))
                result.Errors.Add($"Dòng {number} · ngày sinh thiếu hoặc không hợp lệ.");
            result.Learners.Add(new(number, code, name, birth, Read("Giới tính", "Phái"), Read("Nơi sinh"), Read("Lớp", "Mã lớp"),
                Read("Khóa", "Khóa học", "Niên khóa"), Read("Nghề đào tạo", "Ngành", "Nghề", "Ngành học"),
                Read("Số điện thoại", "SĐT", "Điện thoại"), Read("Số hiệu văn bằng", "Số chứng chỉ"), DateValue(Read("Ngày cấp văn bằng")),
                Read("Số vào sổ cấp bằng"), Read("Ngày tốt nghiệp"), Read("Xếp loại", "Xếp loại tốt nghiệp"), Read("ĐTKKH", "Điểm tổng kết")));
        }
        if (result.Learners.Count == 0) result.Errors.Add("Bảng người học chưa có dòng dữ liệu.");
        return result;
    }

    private static void CheckFile(string path)
    {
        if (!string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("Chọn tệp Excel định dạng .xlsx.");
        if (new FileInfo(path).Length > 10 * 1024 * 1024)
            throw new InvalidDataException("Tệp Excel vượt quá 10 MB.");
    }
    private static IXLRow? FindLearnerHeader(IXLWorksheet sheet) => sheet.RowsUsed().Take(20).FirstOrDefault(row =>
    {
        var keys = row.CellsUsed().Select(c => Key(Display(c))).ToHashSet();
        return keys.Overlaps(["tt", "stt", "sott", "mssv", "masv", "masinhvien", "mahocsinh", "mahocvien", "studentid"]) &&
               (keys.Overlaps(["hovaten", "hoten", "tensinhvien", "tenhocsinh", "fullname"]) || keys.IsSupersetOf(["hodem", "ten"]));
    });

    private static WorkbookTable ReadTable(IXLWorksheet sheet, IXLRow header)
    {
        var width = header.LastCellUsed()?.Address.ColumnNumber ?? 0;
        var columns = Enumerable.Range(1, width).Select(i => Display(header.Cell(i))).ToArray();
        var rows = sheet.RowsUsed().Where(r => r.RowNumber() > header.RowNumber())
            .Select(row => Enumerable.Range(1, width).Select(i => Display(row.Cell(i))).ToArray())
            .Where(values => values.Any(v => v.Length > 0)).ToArray();
        return new(sheet.Name, columns, rows);
    }

    private static string Display(IXLCell c)
    {
        if (c.DataType == XLDataType.DateTime) return c.GetDateTime().ToString("dd/MM/yyyy", Culture);
        return c.GetFormattedString(Culture).Trim();
    }

    internal static string DateValue(string value)
    {
        if (DateTime.TryParseExact(value, new[] { "d/M/yyyy", "d-M-yyyy", "yyyy-MM-dd" }, Culture, DateTimeStyles.None, out var date))
            return date.ToString("dd/MM/yyyy", Culture);
        if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var serial) && serial >= 61 && serial < 100000)
            return DateTime.FromOADate(serial).ToString("dd/MM/yyyy", Culture);
        return value;
    }

    internal bool Has(string sheet) =>
        Tables.TryGetValue(Key(sheet), out var table) && table.Rows.Length > 0 ||
        Key(sheet) == "totnghiepcapbang" && Learners.Any(l => l.Diploma.Length > 0 || l.Graduation.Length > 0);

    internal static void SaveTemplate(string path)
    {
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("SinhVien");
        for (var i = 0; i < LearnerHeaders.Length; i++)
        {
            sheet.Cell(1, i + 1).Value = LearnerHeaders[i];
            sheet.Column(i + 1).Width = Math.Max(12, LearnerHeaders[i].Length + 5);
        }
        foreach (var i in new[] { 7, 9, 16, 18 }) sheet.Column(i).Style.NumberFormat.Format = "@";
        var header = sheet.Range(1, 1, 1, LearnerHeaders.Length);
        header.Style.Fill.BackgroundColor = XLColor.FromHtml("#245A46");
        header.Style.Font.FontColor = XLColor.White;
        header.Style.Font.Bold = true;
        sheet.SheetView.FreezeRows(1);
        book.SaveAs(path);
    }
}