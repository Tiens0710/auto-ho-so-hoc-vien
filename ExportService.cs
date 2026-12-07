using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace CmeDesktop;

public record FormDefinition(string Key, string Title, string Code, bool Admission, bool Sheet = false)
{
    public string Extension => Sheet ? ".xlsx" : ".docx";
    public string Folder => Admission ? "01_Ho_so_dau_vao" : "02_Ho_so_dau_ra";
}

public static partial class ExportService
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly CultureInfo Vietnamese = CultureInfo.GetCultureInfo("vi-VN");

    public static IReadOnlyList<FormDefinition> Forms { get; } =
    [
        new("admission-council", "Quyết định thành lập Hội đồng tuyển sinh", "QĐ-TCMT", true),
        new("admission-minutes", "Biên bản họp Hội đồng tuyển sinh", "BB-HĐTS", true),
        new("admission-result", "Quyết định công nhận trúng tuyển", "QĐ-TCMT", true),
        new("opening", "Quyết định mở lớp", "QĐ-TCMT", true),
        new("notice", "Giấy báo nhập học", "", true),
        new("exam-council", "Quyết định thành lập Hội đồng thi", "QĐ-TCMT", false),
        new("exam-plan", "Kế hoạch thi", "KH-TCMT", false),
        new("marks", "Bảng điểm thi", "", false, true),
        new("summary", "Bảng tổng hợp kết quả", "", false, true),
        new("exam-minutes", "Biên bản xét công nhận kết quả thi", "BB-TCMT", false),
        new("completion", "Quyết định công nhận hoàn thành", "QĐ-TCMT", false)
    ];

    public static string Export(CourseWorkbook course, IReadOnlyList<FormDefinition> forms, string parent, bool omitEthnicity)
    {
        if (course.Learners.Count == 0 || forms.Count == 0) throw new InvalidDataException("Cần có học viên và ít nhất một văn bản.");
        var title = course.Get("Topic");
        var invalid = Path.GetInvalidFileNameChars();
        var label = new string(title.Select(c => invalid.Contains(c) || char.IsControl(c) ? '-' : c).ToArray()).Trim().TrimEnd('.');
        if (label.Length > 72) label = label[..72].TrimEnd().TrimEnd('.');
        if (label.Length == 0) label = "Lớp mới";
        var path = Path.Combine(parent, $"CME - {label}");
        for (var number = 2; Directory.Exists(path) || File.Exists(path); number++)
            path = Path.Combine(parent, $"CME - {label} ({number})");
        var temporary = Path.Combine(parent, ".cme-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(temporary);
        try
        {
            foreach (var form in forms)
            {
                var folder = Path.Combine(temporary, form.Folder);
                Directory.CreateDirectory(folder);
                var target = Path.Combine(folder, $"{form.Title}{form.Extension}");
                CopyEmbeddedTemplate(form.Key + form.Extension, target);
                if (form.Sheet) ExportSheet(course, form, target);
                else ExportWord(course, form, target, omitEthnicity);
            }
            Directory.Move(temporary, path);
            return path;
        }
        finally
        {
            if (Directory.Exists(temporary)) Directory.Delete(temporary, true);
        }
    }

    private static void CopyEmbeddedTemplate(string filename, string target)
    {
        var resourceName = "CmeDesktop.Templates." + filename;
        using var source = typeof(ExportService).Assembly.GetManifestResourceStream(resourceName)
            ?? throw new FileNotFoundException("Không tìm thấy mẫu hồ sơ đã đóng gói: " + filename);
        using var destination = File.Create(target);
        source.CopyTo(destination);
    }

    private static void ExportWord(CourseWorkbook course, FormDefinition form, string path, bool omitEthnicity)
    {
        using var package = WordprocessingDocument.Open(path, true);
        var part = package.MainDocumentPart!;
        var doc = ReadPart(part);
        var body = doc.Root!.Element(W + "body")!;
        if (form.Key == "notice")
        {
            if (omitEthnicity)
                foreach (var paragraph in body.Descendants(W + "p").Where(p => HasToken(p, "Ethnicity")))
                {
                    var lastTab = paragraph.Descendants(W + "tab").LastOrDefault();
                    if (lastTab is null) continue;
                    foreach (var text in paragraph.Descendants().SkipWhile(node => node != lastTab).Where(node => node.Name == W + "t"))
                        text.Value = "";
                }
            var elements = body.Elements().Where(e => e.Name != W + "sectPr").ToArray();
            var section = body.Element(W + "sectPr")!;
            foreach (var e in elements) e.Remove();
            for (var i = 0; i < course.Learners.Count; i++)
            {
                foreach (var e in elements.Take(elements.Length - (i == course.Learners.Count - 1 ? 1 : 0)))
                {
                    var copy = Clone(e);
                    Fill(copy, W + "t", key => LearnerField(course.Learners[i], i + 1, key));
                    section.AddBeforeSelf(copy);
                }
            }
        }

        foreach (var roster in body.Descendants(W + "tr").Where(row => HasToken(row, "Row")).GroupBy(row => row.Parent!).ToArray())
        {
            var table = roster.Key;
            if (omitEthnicity)
            {
                var header = table.Elements(W + "tr").First();
                var index = header.Elements(W + "tc").ToList().FindIndex(c => WordText(c) == "Dân tộc");
                if (index >= 0)
                {
                    table.Element(W + "tblGrid")?.Elements(W + "gridCol").ElementAtOrDefault(index)?.Remove();
                    foreach (var existing in table.Elements(W + "tr")) existing.Elements(W + "tc").ElementAt(index).Remove();
                }
            }
            var people = form.Key == "completion" ? course.Learners.Where(l => IsPass(l.Result)).ToArray() : course.Learners.ToArray();
            // Keep one writable row in a draft that has no confirmed completion results.
            FillRepeated(roster.ToArray(), Math.Max(people.Length, 1), (row, i) =>
                Fill(row, W + "t", key => people.Length == 0 ? "" : LearnerField(people[i], i + 1, key)));
        }

        var exam = course.Members.Where(m => m.Council == "exam").ToArray();
        foreach (var council in body.Descendants(W + "tr").Where(row => HasToken(row, "MemberName")).GroupBy(row => row.Parent!).ToArray())
        {
            FillRepeated(council.ToArray(), Math.Max(exam.Length, 1), (row, i) =>
            {
                var member = exam.ElementAtOrDefault(i);
                Fill(row, W + "t", key => key switch
                {
                    "MemberName" => member?.Name ?? "…………",
                    "MemberDescription" => member is null ? "" : Describe(member),
                    _ => null
                });
            });
        }

        var admissionSlots = body.Elements(W + "p").Where(p => HasToken(p, "AdmissionMember")).ToArray();
        if (admissionSlots.Length > 0)
        {
            var members = course.Members.Where(m => m.Council == "admission").ToArray();
            FillRepeated(admissionSlots, Math.Max(members.Length, 1), (paragraph, i) =>
            {
                var member = members.ElementAtOrDefault(i);
                var prefix = form.Key == "admission-council" ? $"{i + 1}. " : "- ";
                Fill(paragraph, W + "t", key => key != "AdmissionMember" ? null
                    : member is null ? "…………" : prefix + JoinDetails(member.Name, Describe(member)));
            });
        }

        var basisKey = "Basis:" + form.Key;
        var basisSlots = body.Elements(W + "p").Where(p => HasToken(p, basisKey)).ToArray();
        var clauses = course.Document(form.Key).Basis.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        if (basisSlots.Length > 0 && clauses.Length > 0)
        {
            FillRepeated(basisSlots, clauses.Length, (paragraph, i) =>
            {
                var nodes = paragraph.Descendants(W + "t").ToArray();
                var marker = nodes.First(node => IsToken(node, basisKey));
                foreach (var node in nodes) node.Value = node == marker ? clauses[i] : "";
            });
        }
        else
            Fill(body, W + "t", key => key == basisKey ? "" : null);
        Fill(body, W + "t", key => Resolve(course, key) ?? "…………");
        WritePart(part, doc);
    }

    private static void FillRepeated(XElement[] slots, int count, Action<XElement, int> fill)
    {
        var last = slots[^1];
        var model = Clone(last);
        for (var i = 0; i < count; i++)
        {
            var slot = i < slots.Length ? slots[i] : Clone(model);
            if (i >= slots.Length)
            {
                last.AddAfterSelf(slot);
                last = slot;
            }
            fill(slot, i);
        }
        foreach (var unused in slots.Skip(count)) unused.Remove();
    }

    private static void ExportSheet(CourseWorkbook course, FormDefinition form, string path)
    {
        using var package = SpreadsheetDocument.Open(path, true);
        var part = package.WorkbookPart!.WorksheetParts.Single();
        var doc = ReadPart(part);
        var root = doc.Root!;
        Fill(root, X + "t", key => Resolve(course, key) ?? "…………");
        var data = root.Element(X + "sheetData")!;
        var model = data.Elements(X + "row").Single(r => (int?)r.Attribute("r") == 15);
        var offset = course.Learners.Count - 24;
        foreach (var row in data.Elements(X + "row").Where(r => (int?)r.Attribute("r") >= 39))
            ShiftRow(row, (int)row.Attribute("r")! + offset);
        foreach (var merge in root.Descendants(X + "mergeCell"))
        {
            var address = (string)merge.Attribute("ref")!;
            merge.SetAttributeValue("ref", RowNumber().Replace(address, m =>
                int.Parse(m.Value) >= 39 ? (int.Parse(m.Value) + offset).ToString() : m.Value));
        }
        var summary = form.Key == "summary";
        for (var i = 0; i < course.Learners.Count; i++)
        {
            var l = course.Learners[i];
            var row = new XElement(model);
            ShiftRow(row, 15 + i);
            string[] values = summary
                ? [(i + 1).ToString(), l.Name, l.Gender, l.Birth, l.Score, "", l.FinalScore, l.Result, l.Note, course.Get("StudyDate")]
                : [(i + 1).ToString(), l.Name, l.Birth, l.Score, "", l.FinalScore, l.Result, l.Note, course.Get("StudyDate")];
            var cells = row.Elements(X + "c").ToArray();
            for (var j = 0; j < values.Length; j++)
                SheetCell(cells[j], values[j], j == 0 || j == (summary ? 4 : 3) || j == (summary ? 6 : 5));
            model.AddBeforeSelf(row);
        }
        model.Remove();
        root.Element(X + "dimension")?.SetAttributeValue("ref",
            $"A1:{(summary ? 'J' : 'I')}{data.Elements(X + "row").Max(r => (int)r.Attribute("r")!)}");
        WritePart(part, doc);
    }

    private static void ShiftRow(XElement row, int index)
    {
        row.SetAttributeValue("r", index);
        foreach (var c in row.Elements(X + "c"))
            c.SetAttributeValue("r", RowNumber().Replace((string)c.Attribute("r")!, index.ToString()));
    }

    private static void SheetCell(XElement cell, string value, bool numeric)
    {
        cell.RemoveNodes();
        cell.SetAttributeValue("t", null);
        if (value.Length == 0) return;
        if (numeric && decimal.TryParse(value.Replace(',', '.'), NumberStyles.Number, CultureInfo.InvariantCulture, out var number))
        {
            cell.SetAttributeValue("t", "n");
            cell.Add(new XElement(X + "v", number.ToString(CultureInfo.InvariantCulture)));
        }
        else
        {
            cell.SetAttributeValue("t", "inlineStr");
            cell.Add(new XElement(X + "is", new XElement(X + "t", value)));
        }
    }

    private static string? LearnerField(Learner l, int row, string key)
    {
        var split = l.Name.LastIndexOf(' ');
        return key switch
        {
            "Row" => row == 0 ? "" : row.ToString(), "LearnerName" => l.Name, "Birth" => l.Birth,
            "Last" => split < 0 ? "" : l.Name[..split], "First" => split < 0 ? l.Name : l.Name[(split + 1)..],
            "Gender" => l.Gender, "Ethnicity" => l.Ethnicity, "Birthplace" => l.Birthplace,
            "Major" => l.Major, "Degree" => l.Degree, "Phone" => l.Phone, "Unit" => l.Unit,
            "Certificate" => l.Certificate, "FinalScore" => l.FinalScore, "Result" => l.Result, "Note" => l.Note,
            _ => null
        };
    }

    private static string? Resolve(CourseWorkbook c, string key)
    {
        if (key.StartsWith("Number:"))
        {
            var id = key[7..];
            var number = c.Document(id).Number;
            var code = Forms.Single(f => f.Key == id).Code;
            return number.Contains('/') || code.Length == 0 ? Draft(number) : $"{Draft(number)}/{code}";
        }
        if (key.StartsWith("Date:"))
        {
            var date = c.Document(key[5..]).Date;
            return CourseWorkbook.TryParseDocumentDate(date, out var parsed)
                ? parsed.ToString("'ngày' dd 'tháng' MM 'năm' yyyy")
                : "ngày …… tháng …… năm ……";
        }
        return key switch
        {
            "TopicUpper" => Draft(c.Get("Topic")).ToUpper(Vietnamese),
            "Count" => c.Learners.Count.ToString(),
            "Passed" => c.Learners.All(l => l.Result.Length == 0) ? "…………" : c.Learners.Count(l => IsPass(l.Result)).ToString(),
            "Failed" => c.Learners.All(l => l.Result.Length == 0) ? "…………" : c.Learners.Count(l => CourseWorkbook.Normalize(l.Result) is "khong dat" or "chua dat").ToString(),
            "Year" => DateTime.TryParse(c.Get("StudyDate"), Vietnamese, DateTimeStyles.None, out var study) ? study.Year.ToString() : "…………",
            "ExamAttendance" => Attendance(c),
            "ExamClosing" => Closing(c, "Exam"),
            "AdmissionClosing" => Closing(c, "Admission"),
            _ => CourseWorkbook.CourseFields.Any(f => f.Key == key) ? Draft(c.Get(key)) : null
        };
    }

    private static string Attendance(CourseWorkbook c)
    {
        var total = c.Members.Count(m => m.Council == "exam");
        var present = c.Get("ExamPresent");
        var absent = int.TryParse(present, out var n) && n >= 0 && n <= total ? (total - n).ToString() : "…………";
        return $"Số thành viên có mặt: {Draft(present)}. Số thành viên vắng mặt: {absent}.";
    }

    private static string Closing(CourseWorkbook c, string group)
    {
        var present = c.Get(group + "Present");
        var votes = c.Get(group + "Votes");
        var rate = int.TryParse(present, out var members) && int.TryParse(votes, out var yes) && members > 0 && yes >= 0 && yes <= members
            ? $"{100m * yes / members:0.##}%" : "…………%";
        return $"Cuộc họp kết thúc lúc {Draft(c.Get(group + "End"))}. Biên bản được thông qua tại cuộc họp. Số thành viên tán thành: {Draft(votes)}/{Draft(present)}, đạt tỷ lệ {rate}.";
    }

    private static string WordText(XElement e) => string.Concat(e.Descendants(W + "t").Select(t => t.Value)).Trim();
    private static bool HasToken(XElement e, string key) => e.Descendants(W + "t").Any(node => IsToken(node, key));
    private static bool IsToken(XElement node, string key) => node.Value.Contains("{{" + key + "}}", StringComparison.Ordinal);
    private static bool IsPass(string value) => CourseWorkbook.Normalize(value) == "dat";
    private static string Draft(string value) => value.Length == 0 ? "…………" : value;
    private static string Describe(Member m) => JoinDetails(m.Position, m.Role);
    private static string JoinDetails(string a, string b) => string.Join(" – ", new[] { a, b }.Where(s => s.Length > 0));

    private static XElement Clone(XElement element)
    {
        var copy = new XElement(element);
        foreach (var attribute in copy.DescendantsAndSelf().Attributes().Where(a => a.Name.LocalName is "paraId" or "textId").ToArray())
            attribute.Remove();
        return copy;
    }

    private static void Fill(XContainer root, XName text, Func<string, string?> lookup)
    {
        foreach (var node in root.Descendants(text))
        {
            var source = node.Value;
            if (!source.Contains("{{")) continue;
            node.Value = Tokens().Replace(source, match => lookup(match.Groups[1].Value) ?? match.Value);
            if (node.Value.Length != node.Value.Trim().Length) node.SetAttributeValue(XNamespace.Xml + "space", "preserve");
        }
    }

    private static XDocument ReadPart(OpenXmlPart part)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        return XDocument.Load(stream, LoadOptions.PreserveWhitespace);
    }

    private static void WritePart(OpenXmlPart part, XDocument document)
    {
        using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
        document.Save(stream, SaveOptions.DisableFormatting);
    }

    [GeneratedRegex(@"\{\{([^{}]+)\}\}")]
    private static partial Regex Tokens();
    [GeneratedRegex(@"\d+")]
    private static partial Regex RowNumber();
}
