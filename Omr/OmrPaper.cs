using System.ComponentModel;
using System.IO;
using System.Windows.Media.Imaging;

namespace CmeDesktop.Omr;

internal sealed class OmrPaper(string path, OmrScan? scan, string? error = null) : INotifyPropertyChanged
{
    public string Path { get; } = path;
    public string FileName => System.IO.Path.GetFileName(Path);
    public BitmapSource? Preview { get; } = scan?.Preview;
    public string StudentId { get; set; } = scan?.StudentId ?? "";
    public string FormCode { get; set; } = scan?.FormCode ?? "";
    public string Answers { get; set; } = scan?.Answers ?? "";
    public string StudentName { get; private set; } = "";
    public string IdentityLabel => StudentId.Length == 0 && FormCode.Length == 0
        ? "Chưa nhận diện số báo danh và mã đề"
        : $"SBD {StudentId} · Mã đề {FormCode}";
    public int? Correct { get; private set; }
    public decimal? Score { get; private set; }
    public string Status { get; private set; } = "";
    public bool CanCorrect => error is null;

    public event PropertyChangedEventHandler? PropertyChanged;

    public void Grade(OmrExam? exam, bool duplicate)
    {
        (Correct, Score) = (null, null);
        StudentName = exam?.Students.GetValueOrDefault(StudentId) ?? "";
        Status = error ?? "";
        if (error is null)
        {
            var uncertain = Answers.Select((answer, index) => (answer, index))
                .Where(value => value.answer == '?').Select(value => value.index + 1).ToArray();
            var issues = new List<string>();
            if (!OmrExam.IsCode(StudentId, 6)) issues.Add("Kiểm tra số báo danh");
            if (!OmrExam.IsCode(FormCode, 3)) issues.Add("Kiểm tra mã đề");
            if (uncertain.Length > 0) issues.Add("Kiểm tra câu " + string.Join(", ", uncertain));
            if (duplicate) issues.Add("Trùng số báo danh");
            if (exam is null) issues.Add("Chưa nạp Excel đáp án");
            else
            {
                if (OmrExam.IsCode(FormCode, 3))
                {
                    if (!exam.Keys.TryGetValue(FormCode, out var examKey)) issues.Add("Mã đề chưa có đáp án");
                    else if (examKey.Length != Answers.Length) issues.Add($"Đáp án có {examKey.Length} câu, phiếu có {Answers.Length} câu");
                }
                if (OmrExam.IsCode(StudentId, 6) && exam.Students.Count > 0 && StudentName.Length == 0)
                    issues.Add("Số báo danh ngoài danh sách");
            }
            if (issues.Count == 0 && exam is not null && exam.Keys.TryGetValue(FormCode, out var key))
            {
                Correct = Answers.Zip(key).Count(pair => pair.First == pair.Second);
                Score = Math.Round(Correct.Value * 10m / Answers.Length, 2, MidpointRounding.AwayFromZero);
            }
            Status = issues.Count == 0 ? "Đã chấm" : string.Join(" · ", issues);
        }
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(null));
    }
}
