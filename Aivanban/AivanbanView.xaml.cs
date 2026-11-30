using System.IO;
using System.Windows;
using Microsoft.Web.WebView2.Core;
using Microsoft.Win32;

namespace CmeDesktop.Aivanban;

public partial class AivanbanView : System.Windows.Controls.UserControl, IDisposable
{
    private readonly CancellationTokenSource stopping = new();
    private LocalServer? server;
    private readonly string workspace;

    public AivanbanView(string workspace)
    {
        this.workspace = workspace;
        InitializeComponent();
        Loaded += Initialize;
    }

    private async void Initialize(object sender, RoutedEventArgs e)
    {
        Loaded -= Initialize;
        try
        {
            var local = await LocalServer.StartAsync(Path.Combine(workspace, "Sessions"), stopping.Token);
            if (stopping.IsCancellationRequested) { local.Dispose(); return; }
            server = local;
            var environment = await CoreWebView2Environment.CreateAsync(userDataFolder: Path.Combine(workspace, "WebView2"));
            if (stopping.IsCancellationRequested) return;
            var options = environment.CreateCoreWebView2ControllerOptions();
            options.IsInPrivateModeEnabled = true;
            await Browser.EnsureCoreWebView2Async(environment, options);
            if (stopping.IsCancellationRequested) return;
            Configure(Browser.CoreWebView2, local);
            Browser.CoreWebView2.Navigate(local.Address.AbsoluteUri);
        }
        catch (WebView2RuntimeNotFoundException)
        {
            ShowError("Máy chưa có Microsoft Edge WebView2 Runtime. Hãy cài WebView2 Runtime rồi mở lại AIVANBAN.");
        }
        catch (Exception ex) when (!stopping.IsCancellationRequested)
        {
            ShowError(ex.Message);
        }
        catch (Exception) when (stopping.IsCancellationRequested) { }
    }

    private void Configure(CoreWebView2 core, LocalServer local)
    {
        core.Settings.AreDevToolsEnabled = false;
        core.Settings.AreDefaultContextMenusEnabled = false;
        core.Settings.IsStatusBarEnabled = false;
        core.Settings.IsPasswordAutosaveEnabled = false;
        core.Settings.IsGeneralAutofillEnabled = false;
        core.AddWebResourceRequestedFilter("http://*/*", CoreWebView2WebResourceContext.All, CoreWebView2WebResourceRequestSourceKinds.All);
        core.AddWebResourceRequestedFilter("https://*/*", CoreWebView2WebResourceContext.All, CoreWebView2WebResourceRequestSourceKinds.All);
        core.WebResourceRequested += (_, request) =>
        {
            if (local.Owns(request.Request.Uri)) request.Request.Headers.SetHeader(LocalServer.TokenHeader, local.Token);
            else request.Response = core.Environment.CreateWebResourceResponse(null, 403, "Forbidden", "");
        };
        core.NavigationStarting += (_, nav) => nav.Cancel = !local.Owns(nav.Uri) && nav.Uri != "about:blank";
        core.NewWindowRequested += (_, request) =>
        {
            request.Handled = true;
            if (local.Owns(request.Uri)) core.Navigate(request.Uri);
        };
        core.PermissionRequested += (_, permission) => permission.State = CoreWebView2PermissionState.Deny;
        core.DownloadStarting += (_, download) =>
        {
            if (!local.Owns(download.DownloadOperation.Uri))
            {
                download.Cancel = true;
                return;
            }
            var file = Path.GetFileName(download.ResultFilePath);
            var dialog = new SaveFileDialog
            {
                Title = "Lưu tệp từ AIVANBAN",
                FileName = file,
                Filter = Path.GetExtension(file).ToLowerInvariant() switch
                {
                    ".xlsx" => "Bảng Excel (*.xlsx)|*.xlsx",
                    ".pdf" => "Tài liệu PDF (*.pdf)|*.pdf",
                    ".zip" => "Bộ hồ sơ ZIP (*.zip)|*.zip",
                    _ => "Tất cả tệp|*.*"
                },
                OverwritePrompt = true
            };
            download.Handled = true;
            if (dialog.ShowDialog(Window.GetWindow(this)) == true) download.ResultFilePath = dialog.FileName;
            else download.Cancel = true;
        };
        core.HistoryChanged += (_, _) => Back.IsEnabled = core.CanGoBack;
        core.NavigationCompleted += (_, result) =>
        {
            if (result.IsSuccess)
            {
                Notice.Visibility = Visibility.Collapsed;
                Browser.Visibility = Visibility.Visible;
                Home.IsEnabled = true;
            }
            else if (result.WebErrorStatus != CoreWebView2WebErrorStatus.OperationCanceled)
                ShowError("Không mở được trang AIVANBAN. Dùng nút Trang đầu để thử lại.");
        };
        core.ProcessFailed += (_, _) => ShowError("Cửa sổ hiển thị đã dừng. Hãy đóng và mở lại AIVANBAN.");
    }

    private void GoBack(object sender, RoutedEventArgs e)
    {
        if (Browser.CoreWebView2 is { CanGoBack: true } core) core.GoBack();
    }

    private void GoHome(object sender, RoutedEventArgs e)
    {
        if (server is not null) Browser.CoreWebView2?.Navigate(server.Address.AbsoluteUri);
    }

    private void ShowError(string message)
    {
        NoticeTitle.Text = "Chưa mở được AIVANBAN";
        NoticeMessage.Text = message;
        Browser.Visibility = Visibility.Hidden;
        Notice.Visibility = Visibility.Visible;
    }

    public void Dispose()
    {
        stopping.Cancel();
        Browser.Dispose();
        server?.Dispose();
        stopping.Dispose();
    }
}