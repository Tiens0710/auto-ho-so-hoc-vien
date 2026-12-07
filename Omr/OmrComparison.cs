using System.Windows;
using System.Windows.Media;

namespace CmeDesktop.Omr;

internal static class OmrComparison
{
    private static readonly Pen KeyOutline = Outline(49, 133, 60, .65);
    private static readonly Pen WrongOutline = Outline(192, 48, 45, .75);
    private static readonly Pen ReviewOutline = Outline(163, 102, 0, .6, DashStyles.Dash);

    public static ImageSource? Draw(OmrPaper paper, string? key)
    {
        if (paper.Preview is not { } preview) return null;
        var group = new DrawingGroup();
        using (var drawing = group.Open())
        {
            drawing.DrawImage(preview, new Rect(0, 0, 210, 297));
            for (var i = 0; i < paper.Answers.Length; i++)
            {
                var answer = paper.Answers[i];
                if (key?.Length == paper.Answers.Length)
                {
                    var correct = key[i];
                    DrawBubble(drawing, i, correct, KeyOutline, paper.Answers.Length);
                    if (answer is >= 'A' and <= 'D' && answer != correct)
                        DrawBubble(drawing, i, answer, WrongOutline, paper.Answers.Length);
                }
                if (answer == '?')
                {
                    var first = OmrReader.AnswerCenter(i, 0, paper.Answers.Length);
                    var last = OmrReader.AnswerCenter(i, 3, paper.Answers.Length);
                    drawing.DrawRoundedRectangle(null, ReviewOutline,
                        new Rect(first.X - 3.4, first.Y - 3.8, last.X - first.X + 6.8, 7.6), 1.1, 1.1);
                }
            }
        }
        var image = new DrawingImage(group);
        image.Freeze();
        return image;
    }

    private static void DrawBubble(DrawingContext drawing, int question, char answer, Pen pen, int count) =>
        drawing.DrawEllipse(null, pen, OmrReader.AnswerCenter(question, answer - 'A', count), 2.65, 2.65);

    private static Pen Outline(byte r, byte g, byte b, double thickness, DashStyle? dash = null)
    {
        var pen = new Pen(new SolidColorBrush(Color.FromRgb(r, g, b)), thickness) { DashStyle = dash ?? DashStyles.Solid };
        pen.Freeze();
        return pen;
    }
}
