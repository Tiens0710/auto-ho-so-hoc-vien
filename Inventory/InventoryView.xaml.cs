using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Microsoft.Win32;
using QRCoder;

namespace CmeDesktop.Inventory;

public partial class InventoryView : UserControl
{
    private sealed record Room(string Code, string Name, int Floor, int Row, int Column, int Span, string[] Shelves)
    {
        public string Label => Floor == 0 ? $"{Code} · {Name}" : $"Sơ đồ cũ · Tầng {Floor} · {Name} ({Code})";
    }

    private static readonly Room[] Rooms =
    [
        new("A1", "Phòng thầy Hiệp", 0, 3, 3, 14, []),
        new("A2", "Kho", 0, 3, 17, 13, []),
        new("A3", "Phòng cô Thư", 0, 3, 30, 16, []),
        new("A4", "Phòng nhân viên", 0, 4, 32, 14, []),
        new("A5", "Phòng cô Ngọc", 0, 4, 3, 14, []),
        new("B1", "Hội trường", 0, 2, 17, 14, []),
        new("B2", "Phòng cô Loan", 0, 2, 31, 8, []),
        new("B3", "Kế toán", 0, 2, 39, 8, []),
        new("B4", "Trường cấp 3", 0, 2, 47, 8, []),
        new("B5", "Phòng máy", 0, 2, 57, 8, []),
        new("B6", "STEAM", 0, 2, 65, 8, []),
        new("B7", "Chưa đặt tên", 0, 2, 73, 8, []),
        new("B8", "Văn phòng thầy Hiệp", 0, 2, 83, 8, []),
        new("B9", "Thư viện", 0, 2, 91, 8, []),
        new("BX", "Bãi xe", 0, 0, 17, 17, []),
        new("PH", "Phòng học chưa đặt tên", 0, 0, 38, 41, []),
        new("P.101", "Phòng thực hành", 1, 0, 0, 4, ["Tủ A", "Kệ B"]),
        new("K.01", "Kho vật tư", 1, 0, 4, 2, ["Kệ 1", "Kệ 2"]),
        new("P.102", "Phòng thiết bị", 1, 2, 0, 3, ["Tủ thiết bị"]),
        new("P.103", "Phòng học", 1, 2, 3, 3, ["Tủ đồ dùng"]),
        new("P.201", "Phòng mô phỏng", 2, 0, 0, 3, ["Tủ A", "Kệ B"]),
        new("P.202", "Phòng máy", 2, 0, 3, 3, ["Tủ mạng"]),
        new("K.02", "Kho tầng 2", 2, 2, 0, 6, ["Kệ 1", "Kệ 2"])
    ];
    // Keep the groups and their relative positions from the school plan.
    private const double EastSectionOffset = 14;
    private static readonly (string Code, Rect Bounds)[] CampusLayout =
    [
        ("A1", new(79, 266, 49, 40)),
        ("A2", new(132, 266, 49, 40)),
        ("A3", new(185, 266, 49, 40)),
        ("A4", new(185, 310, 49, 40)),
        ("A5", new(79, 310, 49, 40)),
        ("B1", new(222 + EastSectionOffset, 168, 56, 53)),
        ("B2", new(280 + EastSectionOffset, 168, 29, 53)),
        ("B3", new(311 + EastSectionOffset, 168, 29, 53)),
        ("B4", new(342 + EastSectionOffset, 168, 29, 53)),
        ("B5", new(385 + EastSectionOffset, 168, 30, 53)),
        ("B6", new(417 + EastSectionOffset, 168, 30, 53)),
        ("B7", new(449 + EastSectionOffset, 168, 30, 53)),
        ("B8", new(493 + EastSectionOffset, 168, 33, 53)),
        ("B9", new(528 + EastSectionOffset, 168, 33, 53)),
        ("BX", new(213 + EastSectionOffset, 29, 78, 45)),
        ("PH", new(311 + EastSectionOffset, 29, 168, 45))
    ];
    private readonly InventoryStore store = new();
    private InventoryItem[] inventory = [];
    private Room current = Rooms[0];
    private bool changingRoom;

    public InventoryView()
    {
        InitializeComponent();
        ReadInventory();
        SelectRoom(current);
    }

    private bool ReadInventory()
    {
        try { inventory = store.Read(); return true; }
        catch (Exception ex) when (IsStorageError(ex))
        {
            Status.Text = "Không mở được dữ liệu vật tư. " + ex.Message;
            return false;
        }
    }

    private static bool IsStorageError(Exception ex) =>
        ex is IOException or InvalidDataException or UnauthorizedAccessException or JsonException;

    private Brush Color(string key) => (Brush)FindResource(key);

    private void OnFloor(object sender, SelectionChangedEventArgs e)
    {
        if (!changingRoom && Plan is not null && Floor.SelectedIndex >= 0)
            SelectRoom(Rooms.First(room => room.Floor == Floor.SelectedIndex));
    }

    private void SelectRoom(Room room, InventoryItem? selected = null)
    {
        changingRoom = true;
        current = room;
        Floor.SelectedIndex = room.Floor;
        RoomCode.Text = room.Floor == 0 ? room.Code : $"Sơ đồ cũ · Tầng {room.Floor} · {room.Code}";
        RoomName.Text = room.Name;
        Shelf.ItemsSource = new[] { "Toàn bộ phòng", "Trong phòng" }.Concat(Shelves(room)).ToArray();
        Shelf.SelectedIndex = 0;
        changingRoom = false;
        DrawPlan();
        ShowItems(selected?.Id);
    }

    private string[] Shelves(Room room) => room.Shelves.Concat(inventory
        .Where(item => item.Location.Room == room.Code && item.Location.Shelf.Length > 0)
        .Select(item => item.Location.Shelf)).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();

    private void DrawPlan()
    {
        Plan.Children.Clear();
        Plan.RowDefinitions.Clear();
        Plan.ColumnDefinitions.Clear();
        if (current.Floor == 0)
        {
            DrawCampus();
            return;
        }
        foreach (var height in new[] { new GridLength(1, GridUnitType.Star), new GridLength(31), new GridLength(1, GridUnitType.Star) })
            Plan.RowDefinitions.Add(new RowDefinition { Height = height });
        for (var i = 0; i < 6; i++) Plan.ColumnDefinitions.Add(new ColumnDefinition());
        var hall = new Border
        {
            Background = Color("Frame"), Margin = new Thickness(0, 1, 0, 1),
            Child = new TextBlock
            {
                Text = "HÀNH LANG", FontSize = 11, Foreground = Color("Muted"),
                HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center
            }
        };
        Grid.SetRow(hall, 1);
        Grid.SetColumnSpan(hall, 6);
        Plan.Children.Add(hall);
        foreach (var room in Rooms.Where(room => room.Floor == current.Floor))
        {
            var count = inventory.Count(item => item.Location.Room == room.Code);
            var active = room == current;
            var furniture = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 6) };
            var warehouse = room.Code.StartsWith("K.", StringComparison.Ordinal);
            for (var i = 0; i < (warehouse ? 2 : 3); i++)
                furniture.Children.Add(new Border
                {
                    Width = warehouse ? 18 : 13, Height = warehouse ? 13 : 9, CornerRadius = new CornerRadius(2),
                    BorderThickness = new Thickness(1), BorderBrush = Color("Muted"), Margin = new Thickness(0, 0, 4, 0)
                });
            var label = new StackPanel();
            label.Children.Add(furniture);
            label.Children.Add(new TextBlock { Text = room.Name, TextWrapping = TextWrapping.Wrap, FontWeight = FontWeights.SemiBold });
            label.Children.Add(new TextBlock { Text = $"{room.Code} · {count} món", TextWrapping = TextWrapping.Wrap, FontSize = 12, Foreground = Color("Muted") });
            var button = new Button
            {
                Style = (Style)FindResource(active ? "Primary" : "Action"), Content = label,
                Background = Color(active ? "Tint" : "Paper"), Foreground = Color(active ? "Accent" : "Ink"),
                BorderBrush = Color(active ? "Accent" : "Paper"), BorderThickness = new Thickness(active ? 2 : 0),
                Margin = new Thickness(1), Padding = new Thickness(8),
                HorizontalContentAlignment = HorizontalAlignment.Stretch,
                ToolTip = room.Label
            };
            System.Windows.Automation.AutomationProperties.SetName(button, $"{room.Label}, {count} vật tư");
            button.Click += (_, _) => { SelectRoom(room); Plan.Children.OfType<Button>().First(b => Equals(b.ToolTip, room.Label)).Focus(); };
            Grid.SetRow(button, room.Row);
            Grid.SetColumn(button, room.Column);
            Grid.SetColumnSpan(button, room.Span);
            Plan.Children.Add(button);
        }
    }

    private void DrawCampus()
    {
        var drawing = new Canvas { Width = 603, Height = 372 };
        Plan.Children.Add(new Viewbox { Child = drawing, Stretch = Stretch.Uniform });
        var wall = new SolidColorBrush(System.Windows.Media.Color.FromRgb(117, 143, 130));
        void Place(UIElement element, double x, double y)
        {
            Canvas.SetLeft(element, x);
            Canvas.SetTop(element, y);
            drawing.Children.Add(element);
        }

        void Frame(double padding, Brush fill, Brush stroke, params string[] codes)
        {
            var bounds = Rect.Empty;
            foreach (var room in CampusLayout.Where(room => codes.Contains(room.Code)))
                bounds.Union(room.Bounds);
            bounds.Inflate(padding, padding);
            Place(new Border
            {
                Width = bounds.Width, Height = bounds.Height, Background = fill, BorderBrush = stroke,
                BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(7), IsHitTestVisible = false
            }, bounds.Left, bounds.Top);
        }

        Frame(7, Color("Frame"), wall, "A1", "A2", "A3", "A4", "A5");
        Frame(9, Color("Paper"), wall, "B1", "B2", "B3", "B4", "B5", "B6", "B7", "B8", "B9");
        Frame(4, Color("Frame"), Color("Line"), "B1", "B2", "B3", "B4");
        Frame(4, Color("Frame"), Color("Line"), "B5", "B6", "B7");
        Frame(4, Color("Frame"), Color("Line"), "B8", "B9");
        Frame(6, Color("Frame"), wall, "BX");
        Frame(6, Color("Frame"), wall, "PH");
        Place(new Border
        {
            BorderBrush = wall, BorderThickness = new Thickness(1), Background = Color("Paper"),
            CornerRadius = new CornerRadius(4), Padding = new Thickness(7, 4, 7, 4),
            Child = new TextBlock { Text = "Cổng chính", Foreground = Color("Muted"), FontSize = 11 },
            IsHitTestVisible = false
        }, 48, 209);
        Place(new TextBlock { Text = "Dãy A", FontSize = 12, FontWeight = FontWeights.SemiBold, Foreground = Color("Muted") }, 79, 241);
        Place(new TextBlock { Text = "Dãy B", FontSize = 12, FontWeight = FontWeights.SemiBold, Foreground = Color("Muted") }, 222 + EastSectionOffset, 140);

        foreach (var (code, bounds) in CampusLayout)
        {
            var room = Rooms.Single(room => room.Code == code);
            var active = room == current;
            var count = inventory.Count(item => item.Location.Room == room.Code);
            var button = new Button
            {
                Template = (ControlTemplate)FindResource("CampusRoomButton"),
                Tag = new RectangleGeometry(new Rect(0, 0, bounds.Width, bounds.Height), 4, 4),
                Width = bounds.Width, Height = bounds.Height,
                Content = new TextBlock
                {
                    Text = room.Code is "BX" or "PH" ? room.Name : room.Code,
                    FontSize = 13, FontWeight = FontWeights.SemiBold,
                    TextAlignment = TextAlignment.Center
                },
                Background = Color(active ? "Tint" : "Paper"), Foreground = Color(active ? "Accent" : "Ink"),
                BorderBrush = active ? Color("Accent") : wall,
                ToolTip = $"{room.Label} · {count} vật tư"
            };
            button.Uid = room.Code;
            System.Windows.Automation.AutomationProperties.SetName(button, $"{room.Label}, {count} vật tư");
            button.Click += (_, _) =>
            {
                SelectRoom(room);
                var nextDrawing = (Canvas)((Viewbox)Plan.Children[0]).Child;
                nextDrawing.Children.OfType<Button>().First(b => b.Uid == room.Code).Focus();
            };
            Place(button, bounds.Left, bounds.Top);
        }
    }

    private string? FilterShelf => Shelf.SelectedIndex switch
    {
        0 or -1 => null,
        1 => "",
        _ => Shelf.SelectedItem as string
    };

    private void OnShelf(object sender, SelectionChangedEventArgs e)
    {
        if (!changingRoom && Items is not null) ShowItems();
    }

    private void ShowItems(string? selectedId = null)
    {
        var shelf = FilterShelf;
        var rows = inventory.Where(item => item.Location.Room == current.Code &&
            (shelf is null || string.Equals(item.Location.Shelf, shelf, StringComparison.OrdinalIgnoreCase)))
            .OrderBy(item => item.Name, StringComparer.CurrentCultureIgnoreCase).ToArray();
        Items.ItemsSource = rows;
        ItemCount.Text = $"{rows.Length} vật tư";
        Empty.Visibility = rows.Length == 0 ? Visibility.Visible : Visibility.Collapsed;
        Items.SelectedItem = rows.FirstOrDefault(item => item.Id == selectedId);
        if (Items.SelectedItem is { } item) Items.ScrollIntoView(item);
    }

    private void OnItem(object sender, SelectionChangedEventArgs e)
    {
        if (MoveButton is not null)
            MoveButton.IsEnabled = QrButton.IsEnabled = Items.SelectedItem is InventoryItem;
    }

    private void OnLookup(object sender, RoutedEventArgs e) => FindItem();

    private void OnLookupKey(object sender, KeyEventArgs e)
    {
        if (e.Key != Key.Enter) return;
        e.Handled = true;
        FindItem();
    }

    private void FindItem()
    {
        var query = Lookup.Text.Trim();
        if (query.StartsWith("MTPC:", StringComparison.OrdinalIgnoreCase)) query = query[5..].Trim();
        if (query.Length == 0) { Status.Text = "Nhập ID hoặc nội dung mã QR."; return; }
        if (!ReadInventory()) return;
        var item = inventory.FirstOrDefault(i => string.Equals(i.Id, query, StringComparison.OrdinalIgnoreCase));
        var room = Rooms.FirstOrDefault(r => r.Code == item?.Location.Room);
        if (item is null || room is null) { Status.Text = "Không tìm thấy vật tư theo mã đã nhập."; return; }
        SelectRoom(room, item);
        Status.Text = $"{item.Name} · {item.ShelfLabel}";
    }

    private void OnAdd(object sender, RoutedEventArgs e) => EditLocation(null);

    private void OnMove(object sender, RoutedEventArgs e)
    {
        if (Items.SelectedItem is InventoryItem item) EditLocation(item);
    }

    private void EditLocation(InventoryItem? item)
    {
        var name = new TextBox { Text = item?.Name ?? "", MaxLength = 100, IsReadOnly = item is not null, Padding = new Thickness(6) };
        var room = new ComboBox { ItemsSource = Rooms, DisplayMemberPath = nameof(Room.Label) };
        var shelf = new ComboBox { IsEditable = true };
        void SetShelves()
        {
            shelf.ItemsSource = new[] { "" }.Concat(Shelves((Room)room.SelectedItem)).ToArray();
            shelf.Text = "";
        }
        room.SelectedItem = current;
        SetShelves();
        shelf.Text = item?.Location.Shelf ?? FilterShelf ?? "";
        room.SelectionChanged += (_, _) => SetShelves();
        var stack = new StackPanel { Margin = new Thickness(18) };
        AddField("Tên vật tư", name);
        AddField("Phòng", room);
        AddField("Tủ hoặc kệ (để trống nếu đặt trong phòng)", shelf);
        var feedback = new TextBlock { TextWrapping = TextWrapping.Wrap, Foreground = Color("Muted") };
        stack.Children.Add(feedback);
        var window = Dialog(item is null ? "Thêm vật tư" : "Chuyển vị trí", stack);
        var save = new Button { Content = "Lưu", Style = (Style)FindResource("Primary"), IsDefault = true, HorizontalAlignment = HorizontalAlignment.Right };
        save.Click += (_, _) =>
        {
            var nameText = name.Text.Trim();
            if (nameText.Length == 0) { feedback.Text = "Nhập tên vật tư."; name.Focus(); return; }
            var destination = (Room)room.SelectedItem;
            var shelfText = shelf.Text.Trim();
            if (shelfText.Length > 80) { feedback.Text = "Tên tủ hoặc kệ tối đa 80 ký tự."; shelf.Focus(); return; }
            shelfText = Shelves(destination).FirstOrDefault(z => string.Equals(z, shelfText, StringComparison.OrdinalIgnoreCase)) ?? shelfText;
            try
            {
                inventory = store.Save(nameText, new InventoryLocation(destination.Code, shelfText), item?.Id, out var id);
                SelectRoom(destination, inventory.Single(saved => saved.Id == id));
                Status.Text = item is null ? $"Đã thêm {id}." : $"Đã lưu vị trí của {id}.";
                window.DialogResult = true;
            }
            catch (Exception ex) when (IsStorageError(ex)) { feedback.Text = "Không lưu được. " + ex.Message; }
        };
        stack.Children.Add(save);
        window.Loaded += (_, _) => { if (item is null) name.Focus(); else room.Focus(); };
        window.ShowDialog();

        void AddField(string title, Control control)
        {
            stack.Children.Add(new Label { Content = title, Target = control, Padding = new Thickness(0, 0, 0, 3) });
            control.Margin = new Thickness(0, 0, 0, 10);
            stack.Children.Add(control);
        }
    }

    private void OnQr(object sender, RoutedEventArgs e)
    {
        if (Items.SelectedItem is not InventoryItem item) return;
        var png = PngByteQRCodeHelper.GetQRCode("MTPC:" + item.Id, QRCodeGenerator.ECCLevel.Q, 12);
        using var stream = new MemoryStream(png);
        var bitmap = BitmapFrame.Create(stream, BitmapCreateOptions.None, BitmapCacheOption.OnLoad);
        var image = new Image { Source = bitmap, Width = 152, Height = 152 };
        RenderOptions.SetBitmapScalingMode(image, BitmapScalingMode.NearestNeighbor);
        var label = new StackPanel { Width = 172, Background = Brushes.White, Margin = new Thickness(0, 0, 0, 8) };
        label.Children.Add(image);
        label.Children.Add(new TextBlock { Text = item.Id, Foreground = Brushes.Black, HorizontalAlignment = HorizontalAlignment.Center });
        var stack = new StackPanel { Margin = new Thickness(18) };
        stack.Children.Add(new TextBlock { Text = item.Name, FontSize = 18, FontWeight = FontWeights.SemiBold, TextWrapping = TextWrapping.Wrap });
        stack.Children.Add(label);
        stack.Children.Add(new TextBlock { Text = $"Vị trí hiện tại · {FormatLocation(item.Location)}", TextWrapping = TextWrapping.Wrap });
        stack.Children.Add(new TextBlock { Text = "Lịch sử chuyển vị trí", FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 10, 0, 4) });
        var history = new ListBox { MaxHeight = 130, ItemsSource = item.Moves.Reverse()
            .Select(move => $"{move.At.ToLocalTime():dd/MM/yyyy HH:mm} · {FormatLocation(move.From)} → {FormatLocation(move.To)}").ToArray() };
        if (item.Moves.Length == 0) stack.Children.Add(new TextBlock { Text = "Chưa chuyển vị trí." });
        else stack.Children.Add(history);
        var window = Dialog("Nhãn QR", stack);
        var actions = new WrapPanel { HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 12, 0, 0) };
        stack.Children.Add(actions);
        var export = new Button { Content = "Lưu ảnh QR", Style = (Style)FindResource("Action"), Margin = new Thickness(0, 0, 6, 0) };
        actions.Children.Add(export);
        export.Click += (_, _) =>
        {
            var dialog = new SaveFileDialog { FileName = item.Id + ".png", Filter = "Ảnh PNG (*.png)|*.png" };
            if (dialog.ShowDialog(window) != true) return;
            try { File.WriteAllBytes(dialog.FileName, png); }
            catch (Exception ex) when (IsStorageError(ex)) { MessageBox.Show(window, ex.Message, "Không lưu được ảnh"); }
        };
        var print = new Button { Content = "In nhãn", Style = (Style)FindResource("Primary") };
        actions.Children.Add(print);
        print.Click += (_, _) =>
        {
            var dialog = new PrintDialog();
            if (dialog.ShowDialog() != true) return;
            try { dialog.PrintVisual(label, "Nhãn QR " + item.Id); }
            catch (System.Printing.PrintSystemException ex) { MessageBox.Show(window, ex.Message, "Không in được nhãn"); }
        };
        window.ShowDialog();
    }

    private static string FormatLocation(InventoryLocation location) => string.IsNullOrEmpty(location.Shelf)
        ? location.Room : $"{location.Room} / {location.Shelf}";

    private Window Dialog(string title, UIElement content) => new()
    {
        Title = title, Content = content, Owner = Window.GetWindow(this),
        Width = 465, SizeToContent = SizeToContent.Height, ResizeMode = ResizeMode.NoResize,
        WindowStartupLocation = WindowStartupLocation.CenterOwner,
        Background = Color("Paper"), Foreground = Color("Ink")
    };
}
