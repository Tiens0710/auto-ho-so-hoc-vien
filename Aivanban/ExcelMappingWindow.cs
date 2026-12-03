using System.Windows;
using System.Windows.Controls;

namespace CmeDesktop.Aivanban;

internal sealed class ExcelMappingWindow : Window
{
    private record Column(int Index, string Label);
    private readonly Dictionary<string, ComboBox> selectors = new();
    private readonly ComboBox sheet;
    private readonly TextBlock error = new() { TextWrapping = TextWrapping.Wrap };
    private readonly ExcelColumns preferences;

    internal ExcelLayout Layout => (ExcelLayout)sheet.SelectedItem;
    internal Dictionary<string, int> Mapping => selectors.ToDictionary(p => p.Key, p => ((Column)p.Value.SelectedItem).Index);
    internal bool Remember { get; private set; }

    internal ExcelMappingWindow(ExcelLayout[] layouts, ExcelLayout initial, ExcelColumns preferences)
    {
        this.preferences = preferences;
        Title = "Ghép cột Excel";
        Width = 660;
        Height = 675;
        MinWidth = 500;
        MinHeight = 440;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        SetResourceReference(BackgroundProperty, "Frame");
        var shell = new DockPanel { Margin = new Thickness(22) };
        Content = shell;

        var header = new StackPanel { Margin = new Thickness(0, 0, 0, 13) };
        DockPanel.SetDock(header, Dock.Top);
        shell.Children.Add(header);
        header.Children.Add(new TextBlock { Text = "Ghép cột người học", FontSize = 23, FontWeight = FontWeights.SemiBold });
        header.Children.Add(new TextBlock
        {
            Text = "Chọn sheet và dòng tiêu đề. Bắt buộc có mã, ngày sinh và họ tên hoặc cột Tên.",
            Margin = new Thickness(0, 5, 0, 9), TextWrapping = TextWrapping.Wrap
        });
        sheet = new ComboBox { ItemsSource = layouts, DisplayMemberPath = nameof(ExcelLayout.Label), MinHeight = 32 };
        header.Children.Add(sheet);

        var footer = new StackPanel { Margin = new Thickness(0, 12, 0, 0) };
        DockPanel.SetDock(footer, Dock.Bottom);
        shell.Children.Add(footer);
        footer.Children.Add(error);
        var remember = new CheckBox { Content = "Nhớ cách ghép cho tệp có cùng thứ tự tiêu đề", IsChecked = true, Margin = new Thickness(0, 7, 0, 7) };
        footer.Children.Add(remember);
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
        footer.Children.Add(buttons);
        var cancel = new Button { Content = "Hủy", IsCancel = true, Margin = new Thickness(0, 0, 8, 0) };
        cancel.SetResourceReference(StyleProperty, "Action");
        buttons.Children.Add(cancel);
        var apply = new Button { Content = "Áp dụng và nhập", IsDefault = true };
        apply.SetResourceReference(StyleProperty, "Primary");
        apply.Click += (_, _) =>
        {
            if (!ExcelColumns.Complete(Mapping))
            {
                error.Text = "Chọn đủ các cột bắt buộc trước khi áp dụng.";
                return;
            }
            var assigned = Mapping.Values.Where(i => i > 0).ToArray();
            if (assigned.Distinct().Count() != assigned.Length)
            {
                error.Text = "Mỗi cột Excel chỉ nên ghép với một trường.";
                return;
            }
            Remember = remember.IsChecked == true;
            DialogResult = true;
        };
        buttons.Children.Add(apply);

        var list = new StackPanel();
        shell.Children.Add(new ScrollViewer { Content = list, VerticalScrollBarVisibility = ScrollBarVisibility.Auto });
        foreach (var field in ExcelColumns.Fields)
        {
            var row = new DockPanel { Margin = new Thickness(0, 0, 8, 7) };
            var label = new TextBlock { Text = field.Label == "TT" ? "Mã người học" : field.Label, Width = 155, VerticalAlignment = VerticalAlignment.Center };
            DockPanel.SetDock(label, Dock.Left);
            var combo = new ComboBox { DisplayMemberPath = nameof(Column.Label), MinHeight = 31 };
            row.Children.Add(label);
            row.Children.Add(combo);
            selectors.Add(field.Label, combo);
            list.Children.Add(row);
        }
        sheet.SelectionChanged += (_, _) => SetColumns();
        sheet.SelectedItem = initial;
    }

    private void SetColumns()
    {
        if (sheet.SelectedItem is not ExcelLayout layout) return;
        var map = preferences.Find(layout) ?? ExcelColumns.Suggest(layout);
        var columns = new[] { new Column(0, "Không ghép") }.Concat(layout.Columns.Select((title, i) =>
            new Column(i + 1, $"Cột {i + 1} · {(title.Length == 0 ? "(trống)" : title)}"))).ToArray();
        foreach (var pair in selectors)
        {
            pair.Value.ItemsSource = columns;
            pair.Value.SelectedItem = columns[map.GetValueOrDefault(pair.Key)];
        }
        error.Text = "";
    }
}