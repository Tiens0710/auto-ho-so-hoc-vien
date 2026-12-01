namespace CmeDesktop.Aivanban;

internal record VocationalForm(int Number, string Title, string[] Sheets)
{
    public string Label => $"Mẫu {Number:00} · {Title}";
}

internal record DossierSection(string Title, string[] Columns, string[][] Rows);

internal static class VocationalForms
{
    internal static readonly string[] Levels = ["Sơ cấp", "Trung cấp", "Cao đẳng"];
    private static readonly VocationalForm[] Common =
    [
        new(1, "Tiến độ đào tạo", ["ThongTinKhoaHoc", "LopHoc", "LichDaoTao"]),
        new(2, "Kế hoạch giáo viên", ["GiaoVien", "PhanCongGiangDay"]),
        new(3, "Sổ lên lớp", ["LopHoc", "SinhVien", "GiaoVien", "LichDaoTao", "Diem", "ChuyenCan"]),
        new(4, "Sổ tay giáo viên", ["LopHoc", "SinhVien", "GiaoVien", "Diem", "ChuyenCan"]),
        new(5, "Sổ giáo án lý thuyết", ["GiaoVien", "MonHocMoDun"]),
        new(6, "Sổ giáo án thực hành", ["GiaoVien", "MonHocMoDun"]),
        new(7, "Sổ giáo án tích hợp", ["GiaoVien", "MonHocMoDun"])
    ];

    internal static VocationalForm[] For(string level) =>
    [
        ..Common,
        ..level switch
        {
            "Sơ cấp" => new VocationalForm[]
            {
                Plan(8, "sơ cấp"), Register(9, "Sổ cấp chứng chỉ sơ cấp"), Register(10, "Sổ cấp bản sao chứng chỉ sơ cấp"),
                Register(11, "Sổ quản lý học sinh sơ cấp", true)
            },
            "Trung cấp" => new VocationalForm[]
            {
                Plan(12, "trung cấp"), Register(13, "Sổ cấp bằng tốt nghiệp trung cấp"),
                Register(15, "Sổ quản lý học sinh trung cấp", true), Register(17, "Sổ cấp bản sao bằng trung cấp")
            },
            "Cao đẳng" => new VocationalForm[]
            {
                Plan(12, "cao đẳng"), Register(14, "Sổ cấp bằng tốt nghiệp cao đẳng"),
                Register(16, "Sổ quản lý sinh viên cao đẳng", true), Register(18, "Sổ cấp bản sao bằng cao đẳng")
            },
            _ => throw new ArgumentOutOfRangeException(nameof(level))
        }
    ];

    private static VocationalForm Plan(int number, string level) =>
        new(number, $"Kế hoạch đào tạo {level}", ["ThongTinKhoaHoc", "MonHocMoDun", "LichDaoTao"]);
    private static VocationalForm Register(int number, string name, bool grades = false) =>
        new(number, name, grades ? ["SinhVien", "Diem", "TotNghiepCapBang"] : ["SinhVien", "TotNghiepCapBang"]);

    internal static IReadOnlyList<DossierSection> Sections(VocationalForm form, VocationalWorkbook book)
    {
        var result = new List<DossierSection>();
        foreach (var sheet in form.Sheets)
        {
            switch (sheet)
            {
                case "SinhVien":
                    result.Add(new("Danh sách người học", ["Mã", "Họ và tên", "Ngày sinh", "Nơi sinh", "Lớp", "Khóa", "Nghề/ngành"],
                        book.Learners.Select(l => new[] { l.Code, l.Name, l.Birth, l.Birthplace, l.Class, l.Course, l.Major }).ToArray()));
                    break;
                case "TotNghiepCapBang" when !book.Tables.ContainsKey("totnghiepcapbang"):
                    result.Add(new("Tốt nghiệp và cấp văn bằng", ["Mã", "Họ và tên", "Tốt nghiệp", "Xếp loại", "Số hiệu", "Ngày cấp", "Số vào sổ"],
                        book.Learners.Select(l => new[] { l.Code, l.Name, l.Graduation, l.Classification, l.Diploma, l.DiplomaDate, l.Register }).ToArray()));
                    break;
                case "Diem" when !book.Tables.ContainsKey("diem"):
                    result.Add(new("Điểm tổng kết đã nhập", ["Mã", "Họ và tên", "Điểm tổng kết"],
                        book.Learners.Where(l => l.Score.Length > 0).Select(l => new[] { l.Code, l.Name, l.Score }).ToArray()));
                    break;
                default:
                    if (book.Tables.TryGetValue(VocationalWorkbook.Key(sheet), out var table)) AddTable(result, table);
                    else result.Add(new(sheet, [], []));
                    break;
            }
        }
        if (form.Number is 5 or 6 or 7)
        {
            result.Add(new("Nội dung giáo án", ["Mục", "Nội dung"], new[]
            {
                new[] { "Tên bài", "" }, new[] { "Mục tiêu", "" }, new[] { "Đồ dùng và phương tiện", "" },
                new[] { "Tổ chức dạy học", "" }, new[] { "Đánh giá và hướng dẫn tự học", "" }
            }));
        }
        return result;
    }

    private static void AddTable(List<DossierSection> result, WorkbookTable table)
    {
        var columns = Enumerable.Range(0, table.Columns.Length).Where(i => table.Columns[i].Length > 0).ToArray();
        if (columns.Length <= 7)
        {
            result.Add(Slice(columns));
            return;
        }
        foreach (var group in columns.Skip(1).Chunk(6))
            result.Add(Slice([columns[0], ..group]));

        DossierSection Slice(int[] selected) => new(table.Name, selected.Select(i => table.Columns[i]).ToArray(),
            table.Rows.Select(row => selected.Select(i => row[i]).ToArray()).ToArray());
    }
}