using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace CmeDesktop.Omr;

internal sealed record OmrScan(string StudentId, string FormCode, string Answers, BitmapSource Preview);

internal static class OmrReader
{
    private const int PageWidthMm = 210;
    private const int PageHeightMm = 297;
    private const int PixelsPerMillimetre = 7;

    // Millimetres in the MTPC-40 PDF, measured from the top left.
    private static double TopY(double y) => y * 1.8;
    private static double AnswerY(double y) => 154.8 + (y - 86) * 2.42;
    internal static Point AnswerCenter(int question, int choice, int count)
    {
        var perColumn = count / 4;
        var y = count == 80 ? (80 + (question % perColumn + .5) * 4.65) * 1.60
            : AnswerY(89.3 + (question % perColumn) * 4.6);
        return new Point(28.1 + (question / perColumn) * 46.7 + choice * 7.15, y);
    }

    private static readonly Point[] CornerMarks = [new(7, 12.6), new(203, 12.6), new(203, 284.1471), new(7, 284.1471)];
    private static readonly Point[] InnerMarks =
        (from column in Enumerable.Range(0, 5)
         from y in new[] { 87, 110, 133 }
         select new Point(12.4 + column * 46.7, AnswerY(y)))
        .Concat(from x in new[] { 144d, 179.7, 199 }
                from y in new[] { 31d, 67.5 }
                select new Point(x, TopY(y))).ToArray();

    private static readonly Point[] Corners80 = [new(7, 8.8), new(203, 8.8), new(203, 288), new(7, 288)];
    private static readonly Point[] AnswerMarks80 =
        (from column in Enumerable.Range(0, 5)
         from row in Enumerable.Range(0, 5)
         select new Point(12.4 + column * 46.7, (80 + row * 23.25) * 1.60)).ToArray();
    private static readonly Point[] DigitMarks80 =
        InnerMarks.Skip(15).Select(point => new Point(point.X, point.Y * (1.60 / 1.80))).ToArray();

    public static OmrScan Read(string path)
    {
        var image = Raster.Load(path);
        var transform = FindSheet(image);
        transform.RefineAnswerRows(image);
        var aligned = Rectify(image, transform);
        var student = ReadDigits(149.5, 6);
        var code = ReadDigits(182.5, 3);
        var answers = new char[transform.QuestionCount];
        for (var question = 0; question < answers.Length; question++)
        {
            if (!transform.HasReliableRow(question)) { answers[question] = '?'; continue; }
            var index = question;
            answers[question] = Choose(4, choice =>
            {
                var center = AnswerCenter(index, choice, answers.Length);
                return Fill(aligned, center.X, center.Y, 1.9);
            }, "ABCD", '-');
        }

        return new OmrScan(student, code, new string(answers), CreatePreview(aligned));

        string ReadDigits(double left, int count) => new(Enumerable.Range(0, count).Select(col =>
            Choose(10, digit => Fill(aligned, left + (col + .5) * 4.6,
                (31 + (digit + .5) * 3.65) * (transform.QuestionCount == 80 ? 1.60 : 1.80), 1.62), "0123456789", '?')).ToArray());
    }

    private static char Choose(int count, Func<int, double> score, string symbols, char blank)
    {
        var ranked = Enumerable.Range(0, count).Select(index => (Index: index, Score: score(index)))
            .OrderByDescending(value => value.Score).ToArray();
        var first = ranked[0];
        var second = ranked[1];
        if (first.Score < .10) return blank;
        if (first.Score < .32 || second.Score >= .20 || first.Score - second.Score < .18) return '?';
        return symbols[first.Index];
    }

    private static double Fill(Raster aligned, double x, double y, double radius)
    {
        Span<byte> ring = stackalloc byte[12];
        for (var i = 0; i < ring.Length; i++)
        {
            var angle = i * Math.PI / 6;
            ring[i] = AtMillimetres(aligned, x + Math.Cos(angle) * (radius + .34), y + Math.Sin(angle) * (radius + .34));
        }
        ring.Sort();
        var background = ring[9];
        double darkness = 0;
        var samples = 0;
        for (var dy = -4; dy <= 4; dy++)
        for (var dx = -4; dx <= 4; dx++)
        {
            if (dx * dx + dy * dy > 16) continue;
            var pixel = AtMillimetres(aligned, x + dx * radius * .177, y + dy * radius * .177);
            darkness += Math.Clamp((background - pixel - 14) / Math.Max(35.0, background * .44), 0, 1);
            samples++;
        }
        return darkness / samples;
    }

    private static SheetAlignment FindSheet(Raster image)
    {
        var components = image.FindSquares();
        var corners = Enumerable.Range(0, 4).Select(index => components
            .OrderBy(point => index switch
            {
                0 => point.X / image.Width + point.Y / image.Height,
                1 => -point.X / image.Width + point.Y / image.Height,
                2 => -point.X / image.Width - point.Y / image.Height,
                _ => point.X / image.Width - point.Y / image.Height
            }).Take(9).ToArray()).ToArray();

        foreach (var tl in corners[0])
        foreach (var tr in corners[1])
        foreach (var br in corners[2])
        foreach (var bl in corners[3])
        {
            Point[] outer = [tl, tr, br, bl];
            if (outer.Distinct().Count() != 4 || !IsValidQuad(outer, image.Width * image.Height * .09))
                continue;
            // The inner marks identify the reading direction, including mirrored photos.
            for (var orientation = 0; orientation < 8; orientation++)
            {
                var step = orientation < 4 ? 1 : -1;
                Point[] ordered = Enumerable.Range(0, 4).Select(i => outer[(orientation + i * step + 4) % 4]).ToArray();
                var map80 = Projection.Fit(Corners80, ordered);
                if (map80 is not null && Match80(image, map80, components, ordered) is { } match)
                    return match;

                var map = Projection.Fit(CornerMarks, ordered);
                if (map is null) continue;
                var matches = InnerMarks.Select(point => IsDarkMarker(image, map, point)).ToArray();
                if (matches.Take(15).Count(hit => hit) >= 13 && matches.Skip(15).Count(hit => hit) >= 5)
                    return new SheetAlignment(map);
            }
        }
        if (FindInnerGrid(image, components) is { } grid) return grid;
        throw new InvalidDataException("Không tìm đủ mốc của phiếu MTPC. Chụp rõ toàn bộ phiếu, gồm cả bốn góc.");
    }

    private static SheetAlignment? Match80(Raster image, Projection map, Point[] components, Point[] corners)
    {
        var tolerance = (corners[1] - corners[0]).Length * .032;
        Point[]? Match(Point[] expected)
        {
            var matches = new Point[expected.Length];
            for (var i = 0; i < expected.Length; i++)
            {
                var point = expected[i];
                var candidate = FindNear(components, map.At(point.X, point.Y), tolerance);
                if (candidate is null) return null;
                matches[i] = candidate.Value;
            }
            return matches.Distinct().Count() == matches.Length ? matches : null;
        }

        var digitMarks = Match(DigitMarks80);
        if (digitMarks is null) return null;
        var marks = Match(AnswerMarks80);
        if (marks is null || digitMarks is null || marks.Intersect(digitMarks).Any()) return null;
        var digits = Projection.Fit([DigitMarks80[0], DigitMarks80[4], DigitMarks80[5], DigitMarks80[1]],
            [digitMarks[0], digitMarks[4], digitMarks[5], digitMarks[1]]);
        if (digits is null || !DigitMarks80.All(point => IsDarkMarker(image, digits, point))) return null;
        var panels = new Projection[4, 4];
        for (var col = 0; col < 4; col++)
        for (var row = 0; row < 4; row++)
        {
            var i = col * 5 + row;
            Point[] actual = [marks[i], marks[i + 5], marks[i + 6], marks[i + 1]];
            if (!IsValidQuad(actual, tolerance * tolerance, minimumSide: 12)) return null;
            var local = Projection.Fit(
                [AnswerMarks80[i], AnswerMarks80[i + 5], AnswerMarks80[i + 6], AnswerMarks80[i + 1]], actual);
            if (local is null || !actual.Zip(new[] { i, i + 5, i + 6, i + 1 })
                .All(pair => IsDarkMarker(image, local, AnswerMarks80[pair.Second]))) return null;
            panels[col, row] = local;
        }
        return new SheetAlignment(map, digits, panels, 80);
    }

    private const double GridLeft = 12.4, GridStep = 46.7;
    private static readonly double[] GridRows = [AnswerY(87), AnswerY(110), AnswerY(133)];

    private static SheetAlignment? FindInnerGrid(Raster image, Point[] components)
    {
        // An inner-only scan is accepted only when the two digit grids also match.
        var marks = components.Where(p => image.HasLightSurround(p)).Take(240).ToArray();
        var rows = new List<Point[]>();
        var minWidth = Math.Min(image.Width, image.Height) * .29;
        foreach (var first in marks)
        foreach (var last in marks)
        {
            var across = last - first;
            if (across.Length < minWidth || across.X < 0 || (across.X == 0 && across.Y <= 0)) continue;
            var tolerance = across.Length * .024;
            var line = new Point[5];
            (line[0], line[4]) = (first, last);
            var valid = true;
            for (var column = 1; column < 4; column++)
            {
                var nearest = FindNear(marks, first + across * (column / 4.0), tolerance);
                if (nearest is null) { valid = false; break; }
                line[column] = nearest.Value;
            }
            if (valid) rows.Add(line);
            if (rows.Count >= 140) return null;
        }
        foreach (var first in rows)
        foreach (var second in rows)
        {
            for (var reverse = 0; reverse < 2; reverse++)
            {
                var left = reverse == 0 ? 0 : 4;
                var right = 4 - left;
                var across = first[right] - first[left];
                var down = second[left] - first[left];
                var rowPitch = Vector.CrossProduct(across, down) / across.Length;
                if (rowPitch < across.Length * .17 || rowPitch > across.Length * .52) continue;
                Point[] candidate = [first[left], first[right], second[right], second[left]];
                if (!IsValidQuad(candidate, image.Width * image.Height * .045)) continue;

                var map = Projection.Fit(GridRectangle(0, 0, 4, 1), candidate);
                if (map is null) continue;
                if (Enumerable.Range(1, 3).Any(i =>
                    (map.At(GridLeft + i * GridStep, GridRows[0]) - first[reverse == 0 ? i : 4 - i]).Length > across.Length * .015 ||
                    (map.At(GridLeft + i * GridStep, GridRows[1]) - second[reverse == 0 ? i : 4 - i]).Length > across.Length * .015))
                    continue;

                var digitPoints = InnerMarks.Skip(15).ToArray();
                var digitTargets = new Point[digitPoints.Length];
                var found = true;
                for (var i = 0; i < digitPoints.Length; i++)
                {
                    var predicted = map.At(digitPoints[i].X, digitPoints[i].Y);
                    var nearest = FindNear(marks, predicted, across.Length * .021);
                    if (nearest is null) { found = false; break; }
                    digitTargets[i] = nearest.Value;
                }
                if (!found || digitTargets.Distinct().Count() != digitTargets.Length) continue;
                var digits = Projection.Fit([digitPoints[0], digitPoints[4], digitPoints[5], digitPoints[1]],
                    [digitTargets[0], digitTargets[4], digitTargets[5], digitTargets[1]]);
                if (digits is null || !digitPoints.All(p => IsDarkMarker(image, digits, p))) continue;

                var third = new Point[5];
                for (var i = 0; i < third.Length; i++)
                {
                    var nearest = FindNear(marks, map.At(GridLeft + i * GridStep, GridRows[2]), across.Length * .083);
                    if (nearest is null) { found = false; break; }
                    third[i] = nearest.Value;
                }
                if (!found || third.Distinct().Count() != 5 ||
                    third.Any(p => first.Contains(p) || second.Contains(p) || digitTargets.Contains(p))) continue;
                var upper = reverse == 0 ? first : first.Reverse().ToArray();
                var middle = reverse == 0 ? second : second.Reverse().ToArray();
                var panels = new Projection[4, 2];
                for (var col = 0; col < 4; col++)
                {
                    panels[col, 0] = Projection.Fit(GridRectangle(col, 0, col + 1, 1),
                        [upper[col], upper[col + 1], middle[col + 1], middle[col]])!;
                    panels[col, 1] = Projection.Fit(GridRectangle(col, 1, col + 1, 2),
                        [middle[col], middle[col + 1], third[col + 1], third[col]])!;
                }
                if (panels.Cast<Projection?>().Any(p => p is null)) continue;
                return new SheetAlignment(map, digits, panels);
            }
        }
        return null;
    }

    private static Point[] GridRectangle(int left, int top, int right, int bottom) =>
    [
        new(GridLeft + left * GridStep, GridRows[top]), new(GridLeft + right * GridStep, GridRows[top]),
        new(GridLeft + right * GridStep, GridRows[bottom]), new(GridLeft + left * GridStep, GridRows[bottom])
    ];

    private static Point? FindNear(Point[] markers, Point expected, double distance)
    {
        Point? nearest = null;
        var best = distance * distance;
        foreach (var marker in markers)
        {
            var error = (marker - expected).LengthSquared;
            if (error >= best) continue;
            best = error;
            nearest = marker;
        }
        return nearest;
    }

    private sealed class SheetAlignment(Projection overall, Projection? digits = null, Projection[,]? panels = null, int questionCount = 40)
    {
        private readonly Vector[] corrections = new Vector[questionCount];
        private readonly bool[] reliable = new bool[questionCount];

        private readonly double[] rows = questionCount == 80
            ? Enumerable.Range(0, 5).Select(i => (80 + i * 23.25) * 1.60).ToArray()
            : GridRows;
        public int QuestionCount => questionCount;

        public bool HasReliableRow(int question) => panels is null || reliable[question];

        // The printed circle outlines let us correct small local deviations caused by curved paper.
        public void RefineAnswerRows(Raster image)
        {
            if (panels is null) return;
            for (var q = 0; q < corrections.Length; q++)
            {
                var perColumn = questionCount / 4;
                var map = panels[q / perColumn, (q % perColumn) / 5];
                var best = double.NegativeInfinity;
                var bestEvidence = 0.0;
                for (var dy = -12; dy <= 12; dy++)
                for (var dx = -4; dx <= 4; dx++)
                {
                    var offset = new Vector(dx * .32, dy * .32);
                    var evidence = 0.0;
                    for (var option = 0; option < 4; option++)
                        evidence += CircleContrast(image, map, AnswerCenter(q, option, questionCount) + offset);
                    var score = evidence - .7 * offset.Length;
                    if (score <= best) continue;
                    best = score;
                    bestEvidence = evidence;
                    corrections[q] = offset;
                }
                reliable[q] = bestEvidence >= 27;
            }
        }

        private static double CircleContrast(Raster image, Projection map, Point center)
        {
            double contrast = 0;
            for (var i = 0; i < 16; i++)
            {
                var angle = i * Math.PI / 8;
                var (sin, cos) = Math.SinCos(angle);
                var edge = image.At(map.At(center.X + cos * 1.9, center.Y + sin * 1.9));
                var outside = image.At(map.At(center.X + cos * 2.65, center.Y + sin * 2.65));
                contrast += Math.Clamp(outside - edge, -75, 100);
            }
            return contrast / 16;
        }

        public Point At(double x, double y)
        {
            if (digits is not null && x >= 143 && x <= 200 && y >= 43 && y <= 123)
                return digits.At(x, y);
            if (panels is not null && x >= GridLeft && x <= GridLeft + 4 * GridStep && y >= rows[0] && y <= rows[^1])
            {
                var column = Math.Min(3, (int)((x - GridLeft) / GridStep));
                var part = Math.Min(rows.Length - 2, (int)((y - rows[0]) / (rows[1] - rows[0])));
                var start = column * (questionCount / 4) + part * 5;
                var first = AnswerCenter(start, 0, questionCount).Y;
                var pitch = AnswerCenter(start + 1, 0, questionCount).Y - first;
                var row = (y - first) / pitch;
                Vector offset;
                if (row < 0)
                    offset = corrections[start] * ((y - rows[part]) / (first - rows[part]));
                else if (row >= 4)
                    offset = corrections[start + 4] * ((rows[part + 1] - y) / (rows[part + 1] - first - 4 * pitch));
                else
                {
                    var low = (int)row;
                    var fraction = row - low;
                    offset = corrections[start + low] * (1 - fraction) + corrections[start + low + 1] * fraction;
                }
                return panels[column, part].At(x + offset.X, y + offset.Y);
            }
            return overall.At(x, y);
        }
    }

    private static bool IsValidQuad(Point[] p, double minDoubleArea, double minimumSide = 105)
    {
        double area = 0;
        for (var i = 0; i < 4; i++)
        {
            var a = p[i];
            var b = p[(i + 1) % 4];
            var c = p[(i + 2) % 4];
            if (Vector.CrossProduct(b - a, c - b) <= 0) return false;
            area += a.X * b.Y - a.Y * b.X;
        }
        return area >= minDoubleArea && (p[1] - p[0]).Length >= minimumSide && (p[3] - p[0]).Length >= minimumSide;
    }

    private static bool IsDarkMarker(Raster image, Projection map, Point p)
    {
        var bright = image.At(map.At(p.X - 1.7, p.Y - 1.6));
        var dark = 0;
        for (var y = -1; y <= 1; y++)
        for (var x = -1; x <= 1; x++)
            if (image.At(map.At(p.X + x * .53, p.Y + y * .53)) < Math.Min(155, bright - 35))
                dark++;
        return dark >= 7;
    }

    private static byte AtMillimetres(Raster aligned, double x, double y) =>
        aligned.At(new Point(x * PixelsPerMillimetre, y * PixelsPerMillimetre));

    private static Raster Rectify(Raster photo, SheetAlignment transform)
    {
        const int width = PageWidthMm * PixelsPerMillimetre;
        const int height = PageHeightMm * PixelsPerMillimetre;
        var pixels = new byte[width * height];
        for (var y = 0; y < height; y++)
        for (var x = 0; x < width; x++)
            pixels[y * width + x] = photo.At(transform.At(x / (double)PixelsPerMillimetre, y / (double)PixelsPerMillimetre));
        return new Raster(width, height, pixels);
    }

    private static BitmapSource CreatePreview(Raster aligned)
    {
        const int width = 350, height = 495;
        var pixels = new byte[width * height];
        for (var y = 0; y < height; y++)
        for (var x = 0; x < width; x++)
            pixels[y * width + x] = AtMillimetres(aligned, x * (double)PageWidthMm / width, y * (double)PageHeightMm / height);
        var bitmap = BitmapSource.Create(width, height, 96, 96, PixelFormats.Gray8, null, pixels, width);
        bitmap.Freeze();
        return bitmap;
    }

    private sealed class Raster(int width, int height, byte[] pixels)
    {
        public int Width { get; } = width;
        public int Height { get; } = height;

        public byte At(Point point)
        {
            var x = (int)Math.Round(point.X);
            var y = (int)Math.Round(point.Y);
            return (uint)x < Width && (uint)y < Height ? pixels[y * Width + x] : (byte)255;
        }

        public bool HasLightSurround(Point p)
        {
            var bright = 0;
            for (var i = 0; i < 8; i++)
            {
                var a = i * Math.PI / 4;
                if (At(p + new Vector(Math.Cos(a), Math.Sin(a)) * 8) >= 154) bright++;
            }
            return bright >= 5;
        }

        public static Raster Load(string path)
        {
            using var stream = File.OpenRead(path);
            var decoder = BitmapDecoder.Create(stream, BitmapCreateOptions.PreservePixelFormat, BitmapCacheOption.OnDemand);
            if (decoder.Frames.Count != 1)
                throw new InvalidDataException("Mỗi tệp ảnh phải chứa một phiếu. Hãy tách tệp nhiều trang thành từng ảnh.");
            var frame = decoder.Frames[0];
            if ((long)frame.PixelWidth * frame.PixelHeight > 60_000_000)
                throw new InvalidDataException("Ảnh quá lớn. Hãy thu nhỏ rồi thử lại.");
            var scale = Math.Min(1, 1550.0 / Math.Max(frame.PixelWidth, frame.PixelHeight));
            BitmapSource source = scale < 1 ? new TransformedBitmap(frame, new ScaleTransform(scale, scale)) : frame;
            var gray = new FormatConvertedBitmap(source, PixelFormats.Gray8, null, 0);
            var bytes = new byte[gray.PixelWidth * gray.PixelHeight];
            gray.CopyPixels(bytes, gray.PixelWidth, 0);
            return new Raster(gray.PixelWidth, gray.PixelHeight, bytes);
        }

        public Point[] FindSquares()
        {
            var stride = Width + 1;
            var integral = new int[stride * (Height + 1)];
            for (var y = 0; y < Height; y++)
            {
                var sum = 0;
                for (var x = 0; x < Width; x++)
                    integral[(y + 1) * stride + x + 1] = (sum += pixels[y * Width + x]) + integral[y * stride + x + 1];
            }
            var mask = new bool[pixels.Length];
            var radius = Math.Max(14, Math.Min(Width, Height) / 31);
            for (var y = 0; y < Height; y++)
            {
                var top = Math.Max(0, y - radius);
                var bottom = Math.Min(Height, y + radius + 1);
                for (var x = 0; x < Width; x++)
                {
                    if (pixels[y * Width + x] > 160) continue;
                    var left = Math.Max(0, x - radius);
                    var right = Math.Min(Width, x + radius + 1);
                    var sum = integral[bottom * stride + right] - integral[top * stride + right]
                        - integral[bottom * stride + left] + integral[top * stride + left];
                    mask[y * Width + x] = pixels[y * Width + x] < sum * .77 / ((right - left) * (bottom - top));
                }
            }
            var queue = new int[pixels.Length];
            var points = new List<Point>();
            var maximum = Math.Min(Width, Height) * .085;
            for (var i = 0; i < mask.Length; i++)
            {
                if (!mask[i]) continue;
                var count = 0;
                Add(i);
                var minX = Width;
                var minY = Height;
                var maxX = 0;
                var maxY = 0;
                var sumX = 0.0;
                var sumY = 0.0;
                for (var j = 0; j < count; j++)
                {
                    var index = queue[j];
                    var x = index % Width;
                    var y = index / Width;
                    minX = Math.Min(minX, x);
                    minY = Math.Min(minY, y);
                    maxX = Math.Max(maxX, x);
                    maxY = Math.Max(maxY, y);
                    sumX += x;
                    sumY += y;
                    if (x > 0) Add(index - 1);
                    if (x + 1 < Width) Add(index + 1);
                    if (y > 0) Add(index - Width);
                    if (y + 1 < Height) Add(index + Width);
                }
                var w = maxX - minX + 1;
                var h = maxY - minY + 1;
                if (Math.Min(w, h) >= 5 && Math.Max(w, h) <= maximum && w >= h * .55 && h >= w * .55
                    && count >= w * h * .57)
                    points.Add(new Point(sumX / count, sumY / count));

                void Add(int index)
                {
                    if (!mask[index]) return;
                    queue[count++] = index;
                    mask[index] = false;
                }
            }
            return points.ToArray();
        }
    }

    private sealed class Projection(double[] h)
    {
        public Point At(double x, double y)
        {
            var d = h[6] * x + h[7] * y + 1;
            return Math.Abs(d) < 1e-8 ? new Point(-100000, -100000)
                : new Point((h[0] * x + h[1] * y + h[2]) / d, (h[3] * x + h[4] * y + h[5]) / d);
        }

        public static Projection? Fit(Point[] source, Point[] target)
        {
            var rows = new double[8][];
            for (var i = 0; i < 4; i++)
            {
                var (x, y) = (source[i].X, source[i].Y);
                var (u, v) = (target[i].X, target[i].Y);
                rows[2 * i] = [x, y, 1, 0, 0, 0, -u * x, -u * y, u];
                rows[2 * i + 1] = [0, 0, 0, x, y, 1, -v * x, -v * y, v];
            }
            for (var i = 0; i < 8; i++)
            {
                var pivot = Enumerable.Range(i, 8 - i).MaxBy(row => Math.Abs(rows[row][i]));
                if (Math.Abs(rows[pivot][i]) < 1e-8) return null;
                (rows[i], rows[pivot]) = (rows[pivot], rows[i]);
                var divisor = rows[i][i];
                for (var column = i; column < 9; column++) rows[i][column] /= divisor;
                for (var row = 0; row < 8; row++)
                {
                    if (row == i) continue;
                    var factor = rows[row][i];
                    for (var column = i; column < 9; column++) rows[row][column] -= factor * rows[i][column];
                }
            }
            return new Projection(rows.Select(row => row[8]).ToArray());
        }
    }
}
