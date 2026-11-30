using System.Diagnostics;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Sockets;
using System.Security.Cryptography;

namespace CmeDesktop.Aivanban;

internal sealed class LocalServer : IDisposable
{
    private readonly string sessionDirectory;
    private readonly Process child;
    internal const string TokenHeader = "X-Aivanban-Desktop";
    internal Uri Address { get; }
    internal string Token { get; }

    private LocalServer(Uri address, string token, Process child, string sessionDirectory)
    {
        Address = address;
        Token = token;
        this.child = child;
        this.sessionDirectory = sessionDirectory;
    }

    internal static async Task<LocalServer> StartAsync(string workDirectory, CancellationToken cancellation)
    {
        var app = AppContext.BaseDirectory;
        var php = Path.Combine(app, "php", "php.exe");
        var web = Path.Combine(app, "web");
        var router = Path.Combine(web, "router.php");
        if (!File.Exists(php) || !File.Exists(router))
            throw new InvalidOperationException("Bản đóng gói thiếu PHP hoặc mã xử lý hồ sơ. Hãy giữ nguyên thư mục ứng dụng.");
        cancellation.ThrowIfCancellationRequested();

        var sessionDirectory = Path.GetFullPath(Path.Combine(workDirectory, "run-" + Guid.NewGuid().ToString("N")));
        Directory.CreateDirectory(Path.Combine(sessionDirectory, "sessions"));
        Directory.CreateDirectory(Path.Combine(sessionDirectory, "temp"));

        var listener = new TcpListener(IPAddress.Loopback, 0);
        int port;
        try { listener.Start(); port = ((IPEndPoint)listener.LocalEndpoint).Port; }
        finally { listener.Stop(); }

        var address = new Uri($"http://127.0.0.1:{port}/");
        var token = Convert.ToHexString(RandomNumberGenerator.GetBytes(32));
        var start = new ProcessStartInfo(php) { WorkingDirectory = web, UseShellExecute = false, CreateNoWindow = true };
        foreach (var arg in new[]
        {
            "-n", "-d", "extension_dir=" + Path.Combine(app, "php", "ext"),
            "-d", "extension=fileinfo", "-d", "extension=gd", "-d", "extension=mbstring", "-d", "extension=zip",
            "-d", "upload_max_filesize=10M", "-d", "post_max_size=12M", "-d", "memory_limit=512M",
            "-d", "display_errors=0", "-d", "log_errors=0", "-d", "date.timezone=Asia/Ho_Chi_Minh",
            "-d", "sys_temp_dir=" + Path.Combine(sessionDirectory, "temp"),
            "-d", "upload_tmp_dir=" + Path.Combine(sessionDirectory, "temp"),
            "-S", address.Authority, "-t", Path.Combine(web, "public"), router
        }) start.ArgumentList.Add(arg);
        start.Environment["AIVANBAN_DESKTOP_TOKEN"] = token;
        start.Environment["AIVANBAN_DESKTOP_HOST"] = address.Authority;
        start.Environment["AIVANBAN_STORAGE"] = sessionDirectory;
        start.Environment.Remove("PHP_CLI_SERVER_WORKERS");

        LocalServer? result = null;
        try
        {
            var child = Process.Start(start) ?? throw new InvalidOperationException("Không chạy được PHP.");
            result = new LocalServer(address, token, child, sessionDirectory);
            using var client = result.CreateClient();
            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellation);
            timeout.CancelAfter(TimeSpan.FromSeconds(10));
            while (!timeout.IsCancellationRequested && !child.HasExited)
            {
                try
                {
                    using var response = await client.GetAsync("__ready", timeout.Token);
                    if (response.IsSuccessStatusCode && await response.Content.ReadAsStringAsync(timeout.Token) == "AIVANBAN Desktop")
                        return result;
                }
                catch (HttpRequestException) { }
                await Task.Delay(100, timeout.Token);
            }
            throw new InvalidOperationException("PHP chưa mở được phần xử lý hồ sơ trên máy.");
        }
        catch
        {
            if (result is not null) result.Dispose();
            else DeleteSession(sessionDirectory);
            throw;
        }
    }

    internal HttpClient CreateClient()
    {
        var client = new HttpClient(new HttpClientHandler { AllowAutoRedirect = false, UseProxy = false }) { BaseAddress = Address };
        client.DefaultRequestHeaders.Add(TokenHeader, Token);
        return client;
    }

    internal bool Owns(string uri) => Uri.TryCreate(uri, UriKind.Absolute, out var parsed)
        && parsed.Scheme == Address.Scheme && parsed.Host == Address.Host && parsed.Port == Address.Port;

    public void Dispose()
    {
        try
        {
            if (!child.HasExited)
            {
                child.Kill(entireProcessTree: true);
                child.WaitForExit(2000);
            }
        }
        catch (InvalidOperationException) { }
        finally
        {
            child.Dispose();
            DeleteSession(sessionDirectory);
        }
    }

    private static void DeleteSession(string path)
    {
        if (!Path.IsPathFullyQualified(path) || !Path.GetFileName(path).StartsWith("run-", StringComparison.Ordinal)) return;
        try { Directory.Delete(path, recursive: true); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }
}