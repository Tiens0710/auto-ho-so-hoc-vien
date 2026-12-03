using System.Globalization;
using System.IO;
using System.Text;
using ClosedXML.Excel;

namespace CmeDesktop;

public record Learner(int ExcelRow, string Name, string Birth, string Gender, string Ethnicity, string Birthplace,
    string Major, string Degree, string Phone, string Unit, string Score, string FinalScore, string Result, string Certificate, string Note);
public record Member(string Council, string Name, string Position, string Role);
public record DocumentInfo(string Number, string Date, string Basis = "");
public record ReviewIssue(string Location, string Message)
{
    public override string ToString() => $"{Location}  ·  {Message}";
}

public sealed class CourseWorkbook
{
    public List<Learner> Learners { get; } = [];
    public List<Member> Members { get; } = [];
    public List<ReviewIssue> ImportIssues { get; } = [];
    public Dictionary<string, string> Fields { get; } = new(StringComparer.OrdinalIgnoreCase);
    public Dictionary<string, DocumentInfo> Documents { get; } = new(StringComparer.OrdinalIgnoreCase);

    public string Get(string key) => Fields.GetValueOrDefault(key, "");
    public DocumentInfo Document(string key) => Documents.GetValueOrDefault(key, new("", ""));

    public static readonly (string Key, string Label)[] CourseFields =
    [
        ("Topic", "Tên chuyên đề"), ("StudyDate", "Ngày học"), ("AdmissionDate", "Ngày nhập học"),
        ("ExamDate", "Ngày thi"), ("ExamFormat", "Hình thức thi"), ("Scale", "Thang điểm"),
        ("Hours", "Thời lượng"), ("CourseFormat", "Hình thức đào tạo"), ("Coordinator", "Cán bộ phụ trách"),
        ("Principal", "Hiệu trưởng"), ("AdmissionMeeting", "Bắt đầu họp tuyển sinh"),
        ("AdmissionEnd", "Kết thúc họp tuyển sinh"), ("AdmissionPresent", "Số thành viên tuyển sinh có mặt"),
        ("AdmissionVotes", "Số phiếu tuyển sinh tán thành"), ("ExamMeeting", "Bắt đầu họp xét kết quả"),
        ("ExamEnd", "Kết thúc họp xét kết quả"), ("ExamPresent", "Số thành viên xét kết quả có mặt"),
        ("ExamVotes", "Số phiếu xét kết quả tán thành"), ("ExamSecretary", "Thư ký xét kết quả"),
        ("ExamChair", "Chủ tọa xét kết quả")
    ];

    private static readonly string[] LearnerHeaders =
    [
        "Họ và tên", "Ngày sinh", "Giới tính", "Dân tộc", "Nơi sinh", "Ngành đào tạo",
        "Trình độ đào tạo", "SĐT", "Đơn vị công tác", "Điểm kiểm tra", "Điểm tổng kết",
        "Kết quả", "Số giấy chứng nhận", "Ghi chú"
    ];

    private const string QuickDefaults = "Mặc định của trường";
    private const string QuickCouncil = "Hội đồng mặc định";

    public static CourseWorkbook Read(string path)
    {
        using var workbook = new XLWorkbook(path);
        var result = new CourseWorkbook();
        if (workbook.TryGetWorksheet("Thông tin lớp", out var info))
        {
            var keys = CourseFields.ToDictionary(f => Normalize(f.Label), f => f.Key);
            foreach (var row in info.RowsUsed().Where(r => r.RowNumber() > 1))
            {
                if (!keys.TryGetValue(Normalize(Cell(row.Cell(1))), out var key)) continue;
                result.Fields[key] = Cell(row.Cell(2));
            }
        }
        if (workbook.TryGetWorksheet("Hội đồng", out var council))
        {
            foreach (var row in council.RowsUsed().Where(r => r.RowNumber() > 1))
            {
                var name = Cell(row.Cell(2));
                if (name.Length == 0) continue;
                var group = Normalize(Cell(row.Cell(1)));
                if (group is not ("tuyen sinh" or "thi" or "xet ket qua"))
                {
                    result.ImportIssues.Add(new($"Hội đồng!A{row.RowNumber()}", "Dùng “Tuyển sinh” hoặc “Thi”."));
                    continue;
                }
                result.Members.Add(new(group == "tuyen sinh" ? "admission" : "exam", name, Cell(row.Cell(3)), Cell(row.Cell(4))));
            }
        }
        if (workbook.TryGetWorksheet("Số văn bản", out var documents))
        {
            foreach (var row in documents.RowsUsed().Where(r => r.RowNumber() > 1))
            {
                var key = Cell(row.Cell(1));
                if (ExportService.Forms.Any(f => f.Key == key)) result.Documents[key] = new(Cell(row.Cell(3)), Cell(row.Cell(4)), Cell(row.Cell(5)));
            }
        }

        var courseKeys = CourseFields.ToDictionary(f => Normalize(f.Label), f => f.Key);
        var candidates = workbook.TryGetWorksheet("Học viên", out var people) ? new[] { people } : workbook.Worksheets.ToArray();
        foreach (var sheet in candidates)
        {
            foreach (var row in sheet.RowsUsed().Take(20))
            {
                var headers = new Dictionary<string, int>(StringComparer.Ordinal);
                foreach (var c in row.CellsUsed()) headers.TryAdd(Normalize(Cell(c)), c.Address.ColumnNumber);
                var nameCol = Find(headers, "ho va ten", "ho ten", "ten hoc vien", "ho va ten hoc vien");
                if (nameCol == 0) continue;
                // The compact template puts class details above the roster.
                foreach (var detail in sheet.RowsUsed().Where(d => d.RowNumber() < row.RowNumber()))
                {
                    var value = Cell(detail.Cell(2));
                    if (value.Length > 0 && courseKeys.TryGetValue(Normalize(Cell(detail.Cell(1))), out var field))
                        result.Fields.TryAdd(field, value);
                }
                var column = Find(headers, "diem kiem tra", "diem");
                foreach (var (header, index) in headers)
                {
                    if (!header.StartsWith("diem /") || !decimal.TryParse(header.AsSpan(6), CultureInfo.InvariantCulture, out var scale)) continue;
                    if (column == 0) column = index;
                    if (result.Get("Scale").Length == 0) result.Fields["Scale"] = scale.ToString(CultureInfo.InvariantCulture);
                }
                if (Cell(sheet.Cell("D1")) == QuickDefaults)
                {
                    for (var i = 2; i < row.RowNumber(); i++)
                    {
                        var value = Cell(sheet.Cell(i, 5));
                        if (value.Length > 0 && courseKeys.TryGetValue(Normalize(Cell(sheet.Cell(i, 4))), out var key))
                            result.Fields.TryAdd(key, value);
                    }
                }
                if (result.Members.Count == 0 && Cell(sheet.Cell("I1")) == QuickCouncil)
                {
                    for (var i = 2; i < row.RowNumber(); i++)
                    {
                        var group = Normalize(Cell(sheet.Cell(i, 9)));
                        var name = Cell(sheet.Cell(i, 10));
                        if (name.Length > 0 && group is ("tuyen sinh" or "thi"))
                            result.Members.Add(new(group == "thi" ? "exam" : "admission", name,
                                Cell(sheet.Cell(i, 11)), Cell(sheet.Cell(i, 12))));
                    }
                }
                foreach (var data in sheet.RowsUsed().Where(r => r.RowNumber() > row.RowNumber()))
                {
                    var name = Cell(data.Cell(nameCol));
                    if (name.Length == 0) continue;
                    string Read(params string[] aliases)
                    {
                        var col = Find(headers, aliases);
                        return col == 0 ? "" : Cell(data.Cell(col));
                    }
                    result.Learners.Add(new(data.RowNumber(), name, Read("ngay sinh", "ngay thang nam sinh"), Read("gioi tinh"),
                        Read("dan toc"), Read("noi sinh"), Read("nganh dao tao"), Read("trinh do dao tao", "van bang chuyen mon"),
                        Read("sdt", "so dien thoai", "dien thoai"), Read("don vi cong tac", "noi cong tac"), column == 0 ? "" : Cell(data.Cell(column)),
                        Read("diem tong ket", "diem tong ket khoa hoc", "dtkkh"), Read("ket qua", "dat/khong dat"),
                        Read("so giay chung nhan", "so chung nhan"), Read("ghi chu")));
                }
                return result;
            }
        }
        throw new InvalidDataException("Không tìm thấy cột “Họ và tên” trong file Excel.");
    }

    public IReadOnlyList<ReviewIssue> Validate(IEnumerable<FormDefinition> selected)
    {
        var forms = selected.Select(f => f.Key).ToHashSet();
        var issues = new List<ReviewIssue>(ImportIssues);
        foreach (var (key, label) in CourseFields.Take(9))
            if (Get(key).Length == 0) issues.Add(new("Thông tin lớp", $"Thiếu {label.ToLowerInvariant()}."));
        if (Get("Principal").Length == 0) issues.Add(new("Thông tin lớp", "Thiếu tên hiệu trưởng."));
        foreach (var form in ExportService.Forms.Where(f => forms.Contains(f.Key) && f.Code.Length > 0))
        {
            var data = Document(form.Key);
            if (ExportService.RequiresBasis(form.Key) && data.Basis.Length == 0)
                issues.Add(new("Số văn bản", $"{form.Title} chưa có căn cứ pháp lý."));
            if (data.Number.Length == 0 || data.Date.Length == 0)
                issues.Add(new("Số văn bản", $"{form.Title} còn thiếu số hoặc ngày ban hành."));
        }
        if (forms.Overlaps(["admission-council", "admission-minutes"]) && !Members.Any(m => m.Council == "admission"))
            issues.Add(new("Hội đồng", "Chưa có danh sách hội đồng tuyển sinh."));
        if (forms.Overlaps(["exam-council", "exam-minutes"]) && !Members.Any(m => m.Council == "exam"))
            issues.Add(new("Hội đồng", "Chưa có danh sách hội đồng thi."));
        foreach (var (key, label) in CourseFields.Skip(10))
        {
            var relevant = key.StartsWith("Admission") ? forms.Contains("admission-minutes") : forms.Contains("exam-minutes");
            if (relevant && Get(key).Length == 0) issues.Add(new("Thông tin lớp", $"Thiếu {label.ToLowerInvariant()}."));
        }
        foreach (var learner in Learners)
        {
            var missing = new List<string>();
            if (learner.Birth.Length == 0) missing.Add("ngày sinh");
            if (learner.Gender.Length == 0 && forms.Overlaps(["notice", "summary", "admission-minutes", "admission-result", "opening"])) missing.Add("giới tính");
            if (learner.Score.Length == 0 && forms.Overlaps(["marks", "summary"])) missing.Add("điểm kiểm tra");
            if (learner.Result.Length == 0 && forms.Overlaps(["marks", "summary", "completion", "exam-minutes"])) missing.Add("kết quả");
            if (missing.Count > 0) issues.Add(new($"Học viên · dòng {learner.ExcelRow}", $"{learner.Name} thiếu {string.Join(", ", missing)}."));
        }
        foreach (var duplicate in Learners.GroupBy(l => (Normalize(l.Name), l.Birth)).Where(g => g.Count() > 1))
            issues.Add(new("Học viên", $"Trùng họ tên và ngày sinh tại các dòng {string.Join(", ", duplicate.Select(l => l.ExcelRow))}."));
        return issues;
    }

    public static void CreateQuickTemplate(string path, bool demo = false)
    {
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Học viên");
        sheet.Cell("A1").Value = "HỒ SƠ CME · NHẬP NHANH";
        sheet.Cell("A1").Style.Font.Bold = true;
        string[] details = ["Tên chuyên đề", "Ngày học", "Ngày nhập học", "Ngày thi", "Hình thức thi", "Thang điểm"];
        for (var i = 0; i < details.Length; i++) sheet.Cell(i + 2, 1).Value = details[i];
        sheet.Cell("B6").Value = "Trắc nghiệm";
        sheet.Cell("B7").Value = 10;
        sheet.Cell("B4").FormulaA1 = """IF(B3="","",B3)""";
        sheet.Cell("B5").FormulaA1 = """IF(B3="","",B3)""";
        sheet.Cell("A9").Value = "Điền tên chuyên đề, ngày học và danh sách. Sửa ngày nhập học hoặc ngày thi nếu khác.";
        sheet.Range("A9:G9").Merge();
        sheet.Cell("A9").Style.Font.Italic = true;
        sheet.Range("B2:B3").Style.Fill.BackgroundColor = XLColor.FromHtml("#FFF3CF");
        sheet.Cell("D1").Value = QuickDefaults;
        (string Label, string Value)[] defaults =
        [
            ("Thời lượng", "8 tiết (8 giờ tín chỉ)"),
            ("Hình thức đào tạo", "Bồi dưỡng ngắn hạn"),
            ("Cán bộ phụ trách", "Ông Nguyễn Nhật Tiến"),
            ("Hiệu trưởng", "Nguyễn Thị Anh Thư"),
            ("Thư ký xét kết quả", "Đỗ Thị Hoài Thu"),
            ("Chủ tọa xét kết quả", "Nguyễn Thị Anh Thư")
        ];
        for (var i = 0; i < defaults.Length; i++)
        {
            sheet.Cell(i + 2, 4).Value = defaults[i].Label;
            sheet.Cell(i + 2, 5).Value = defaults[i].Value;
        }
        sheet.Cell("I1").Value = QuickCouncil;
        string[][] council =
        [
            ["Tuyển sinh", "Bà Nguyễn Thị Anh Thư", "Hiệu trưởng", ""],
            ["Tuyển sinh", "Ông Lê Nguyễn Tài", "Phó phòng Đào tạo", ""],
            ["Tuyển sinh", "Bà Ngô Lê Thúy Liễu EM", "Phó Trưởng khoa Y Dược", ""],
            ["Tuyển sinh", "Ông Nguyễn Nhật Tiến", "", "Chủ tọa"],
            ["Tuyển sinh", "Bà Lê Thị Nhã Trân", "Cán bộ Phòng Đào tạo", ""],
            ["Thi", "Bà Nguyễn Thị Anh Thư", "Hiệu trưởng", "Chủ tịch Hội đồng"],
            ["Thi", "Bà Ngô Lê Thúy Liễu EM", "Phó Trưởng khoa Y Dược", ""],
            ["Thi", "Bà Lê Thị Nhã Trân", "Cán bộ Phòng Đào tạo", ""]
        ];
        for (var i = 0; i < council.Length; i++)
            for (var col = 0; col < council[i].Length; col++)
                sheet.Cell(i + 2, col + 9).Value = council[i][col];
        sheet.Range("D1:E1").Style.Font.Bold = true;
        sheet.Range("I1:L1").Style.Font.Bold = true;
        sheet.Column(9).Width = 16;
        sheet.Column(10).Width = 29;
        sheet.Column(11).Width = 29;
        sheet.Column(12).Width = 24;
        sheet.Range("B3:B5").Style.NumberFormat.Format = "dd/mm/yyyy";
        string[] headers = ["Họ và tên", "Ngày sinh", "Giới tính", "Điểm kiểm tra", "Điểm tổng kết", "Kết quả", "Đơn vị công tác"];
        for (var i = 0; i < headers.Length; i++)
        {
            sheet.Cell(11, i + 1).Value = headers[i];
            sheet.Column(i + 1).Width = i == 0 ? 32 : i == 6 ? 29 : 19;
        }
        var header = sheet.Range("A11:G11");
        header.Style.Fill.BackgroundColor = XLColor.FromHtml("#E0ECE8");
        header.Style.Font.Bold = true;
        sheet.Row(11).Height = 22;
        sheet.Column(2).Style.NumberFormat.Format = "dd/mm/yyyy";
        sheet.Column(4).Width = 25;
        sheet.Column(5).Width = 27;
        sheet.SheetView.FreezeRows(11);
        if (demo)
        {
            sheet.Cell("B2").Value = "Lớp CME giả lập";
            sheet.Cell("B3").Value = new DateTime(2026, 11, 4);
            for (var i = 0; i < 3; i++)
            {
                var row = i + 12;
                sheet.Cell(row, 1).Value = $"Học viên mẫu {i + 1:00}";
                sheet.Cell(row, 2).Value = new DateTime(2000, 2, i + 1);
                sheet.Cell(row, 4).Value = 8 + i;
                sheet.Cell(row, 5).Value = 8 + i;
                sheet.Cell(row, 6).Value = "Đạt";
                sheet.Cell(row, 7).Value = "Đơn vị kiểm thử";
            }
        }
        book.SaveAs(path);
    }
    public static void CreateTemplate(string path)
    {
        using var book = new XLWorkbook();
        var info = AddSheet(book, "Thông tin lớp", ["Thông tin", "Giá trị"]);
        for (var i = 0; i < CourseFields.Length; i++) info.Cell(i + 2, 1).Value = CourseFields[i].Label;
        info.Column(1).Width = 47;
        info.Column(2).Width = 60;
        AddSheet(book, "Học viên", LearnerHeaders);
        AddSheet(book, "Hội đồng", ["Hội đồng", "Họ và tên", "Chức vụ", "Vai trò"]);
        var docs = AddSheet(book, "Số văn bản", ["Mã biểu mẫu", "Văn bản", "Số văn bản", "Ngày ban hành", "Căn cứ pháp lý"]);
        var iDoc = 2;
        foreach (var form in ExportService.Forms.Where(f => f.Code.Length > 0 || f.Key == "notice"))
        {
            docs.Cell(iDoc, 1).Value = form.Key;
            docs.Cell(iDoc++, 2).Value = form.Title;
        }
        docs.Column(2).Width = 55;
        docs.Column(5).Width = 66;
        book.SaveAs(path);
    }

    private static IXLWorksheet AddSheet(XLWorkbook book, string name, string[] headers)
    {
        var sheet = book.AddWorksheet(name);
        for (var i = 0; i < headers.Length; i++)
        {
            sheet.Cell(1, i + 1).Value = headers[i];
            sheet.Column(i + 1).Width = Math.Max(19, headers[i].Length + 4);
        }
        var header = sheet.Range(1, 1, 1, headers.Length);
        header.Style.Font.Bold = true;
        header.Style.Fill.BackgroundColor = XLColor.FromHtml("#E0ECE8");
        sheet.SheetView.FreezeRows(1);
        return sheet;
    }

    private static int Find(Dictionary<string, int> headers, params string[] aliases) =>
        aliases.Select(a => headers.GetValueOrDefault(a)).FirstOrDefault(i => i > 0);

    private static string Cell(IXLCell cell)
    {
        if (cell.DataType == XLDataType.DateTime)
        {
            var date = cell.GetDateTime();
            return date.TimeOfDay == TimeSpan.Zero ? date.ToString("dd/MM/yyyy") : date.ToString("dd/MM/yyyy HH:mm");
        }
        return cell.GetFormattedString(CultureInfo.GetCultureInfo("vi-VN")).Trim();
    }

    public static string Normalize(string value)
    {
        var withoutMarks = new string(value.ToLowerInvariant().Replace('đ', 'd').Normalize(NormalizationForm.FormD)
            .Where(c => CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark).ToArray());
        return string.Join(" ", withoutMarks.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
    }
}