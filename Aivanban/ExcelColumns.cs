using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace CmeDesktop.Aivanban;

internal record ExcelLayout(string Sheet, int HeaderRow, string[] Columns, bool Recognized)
{
    internal string Signature => Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(
        JsonSerializer.Serialize(Columns.Select(VocationalWorkbook.Key)))));
    public string Label => $"{Sheet} · dòng tiêu đề {HeaderRow}";
}

internal record ExcelField(string Label, string[] Aliases)
{
    internal int Suggest(string[] columns) =>
        Array.FindIndex(columns, c => Aliases.Any(a => VocationalWorkbook.Key(a) == VocationalWorkbook.Key(c))) + 1;
}

internal sealed class ExcelColumns(string preferencesFile)
{
    internal static readonly ExcelField[] Fields =
    [
        new("TT", ["TT", "STT", "Số TT", "MSSV", "Mã sinh viên", "Mã học sinh", "Mã SV", "Mã học viên", "Student ID"]),
        new("Họ và tên", ["Họ và tên", "Họ tên", "Tên sinh viên", "Tên học sinh", "Full name"]),
        new("Họ đệm", ["Họ đệm"]), new("Tên", ["Tên"]),
        new("Ngày sinh", ["Ngày sinh", "Date of birth", "DOB"]),
        new("Giới tính", ["Giới tính", "Phái"]), new("Nơi sinh", ["Nơi sinh"]),
        new("Lớp", ["Lớp", "Mã lớp"]), new("Khóa", ["Khóa", "Khóa học", "Niên khóa"]),
        new("Nghề đào tạo", ["Nghề đào tạo", "Ngành", "Nghề", "Ngành học"]),
        new("Số điện thoại", ["Số điện thoại", "SĐT", "Điện thoại"]),
        new("Số hiệu văn bằng", ["Số hiệu văn bằng", "Số chứng chỉ"]),
        new("Ngày cấp văn bằng", ["Ngày cấp văn bằng"]), new("Số vào sổ cấp bằng", ["Số vào sổ cấp bằng"]),
        new("Ngày tốt nghiệp", ["Ngày tốt nghiệp"]), new("Xếp loại", ["Xếp loại", "Xếp loại tốt nghiệp"]),
        new("ĐTKKH", ["ĐTKKH", "Điểm tổng kết"])
    ];
    internal static bool Complete(IReadOnlyDictionary<string, int> map) =>
        map.GetValueOrDefault("TT") > 0 && map.GetValueOrDefault("Ngày sinh") > 0 &&
        (map.GetValueOrDefault("Họ và tên") > 0 || map.GetValueOrDefault("Tên") > 0);

    internal static Dictionary<string, int> Suggest(ExcelLayout layout) =>
        Fields.ToDictionary(f => f.Label, f => f.Suggest(layout.Columns));

    internal Dictionary<string, int>? Find(ExcelLayout layout)
    {
        var map = Load().GetValueOrDefault(layout.Signature);
        return map is not null && Complete(map) && map.Values.All(i => i >= 0 && i <= layout.Columns.Length)
            ? map : null;
    }

    private Dictionary<string, Dictionary<string, int>> Load()
    {
        try
        {
            return File.Exists(preferencesFile)
                ? JsonSerializer.Deserialize<Dictionary<string, Dictionary<string, int>>>(File.ReadAllText(preferencesFile)) ?? []
                : [];
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException) { return []; }
    }

    internal bool Save(ExcelLayout layout, Dictionary<string, int> map)
    {
        var records = Load();
        records[layout.Signature] = map;
        var temporary = preferencesFile + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(preferencesFile)!);
            File.WriteAllText(temporary, JsonSerializer.Serialize(records));
            File.Move(temporary, preferencesFile, overwrite: true);
            return true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return false; }
        finally
        {
            try { File.Delete(temporary); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        }
    }
}