using System.Globalization;
using System.Net.Http.Headers;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.DependencyInjection;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace OneDriveMcp.Tests;

public sealed class FakeTokens : IGraphTokenSource
{
    public bool Connected { get; set; } = true;
    public int SignInStarts { get; private set; }

    public Task<string> GetAccessTokenAsync(CancellationToken cancellationToken) => Connected
        ? Task.FromResult(FakeGraph.Token)
        : throw new DriveException("No Microsoft account is connected. An administrator must sign in in the OneDrive MCP web UI.", 503);

    public Task<ConnectionState> GetStateAsync() => Task.FromResult(Connected
        ? new ConnectionState(true, "owner@outlook.com", null, null)
        : new ConnectionState(false, null, SignInStarts > 0 ? new DeviceCodePrompt("ABCD-EFGH", "https://microsoft.com/devicelogin", DateTimeOffset.UtcNow.AddMinutes(15)) : null, null));

    public Task StartSignInAsync(CancellationToken cancellationToken)
    {
        SignInStarts++;
        return Task.CompletedTask;
    }

    public Task DisconnectAsync()
    {
        Connected = false;
        return Task.CompletedTask;
    }
}

/// <summary>Runs the real app on Kestrel (random port) against a fake Graph and a fake Codex Gateway artifact endpoint.</summary>
public sealed class TestHost : IAsyncDisposable
{
    public const string ApiKey = "test-api-key";
    public const string AdminPassword = "test-admin-password";
    public const string ArtifactToken = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJ0123456"; // 43 chars, like Gateway's base64url token

    private readonly WebApplication _app;
    private readonly WebApplication _gateway;

    private TestHost(WebApplication app, WebApplication gateway, FakeGraph graph, FakeTokens tokens, string dataDirectory)
    {
        _app = app;
        _gateway = gateway;
        Graph = graph;
        Tokens = tokens;
        DataDirectory = dataDirectory;
        BaseUrl = app.Urls.Single();
        ArtifactUrl = $"{gateway.Urls.Single()}/_internal/mcp/artifacts/{ArtifactToken}";
    }

    public string BaseUrl { get; }
    public string ArtifactUrl { get; }
    public string DataDirectory { get; }
    public FakeGraph Graph { get; }
    public FakeTokens Tokens { get; }

    /// <summary>What the fake Gateway serves at <see cref="ArtifactUrl"/>.</summary>
    public byte[] GatewayFile { get; set; } = "gateway file"u8.ToArray();

    public RootStore Roots => _app.Services.GetRequiredService<RootStore>();

    public static async Task<TestHost> StartAsync(double maxFileMb = 1, bool selectRoot = true)
    {
        var graph = await FakeGraph.StartAsync();
        var gateway = WebApplication.Create();
        gateway.Urls.Add("http://127.0.0.1:0");
        TestHost? host = null;
        gateway.MapGet("/_internal/mcp/artifacts/{token}", (string token, HttpResponse response) =>
        {
            if (token != ArtifactToken) return Results.NotFound();
            response.Headers["X-Content-SHA256"] = Convert.ToHexStringLower(SHA256.HashData(host!.GatewayFile));
            return Results.File(host.GatewayFile, "application/octet-stream");
        });
        await gateway.StartAsync();

        var tokens = new FakeTokens();
        var dataDirectory = Path.Combine(Path.GetTempPath(), "onedrive-mcp-tests-" + Guid.NewGuid().ToString("N"));
        var app = App.Create(
        [
            "--urls=http://127.0.0.1:0",
            $"--ONEDRIVE_MCP_API_KEY={ApiKey}",
            $"--ONEDRIVE_ADMIN_PASSWORD={AdminPassword}",
            "--ONEDRIVE_CLIENT_ID=00000000-0000-0000-0000-000000000000",
            $"--ONEDRIVE_DATA_DIR={dataDirectory}",
            $"--ONEDRIVE_MAX_FILE_MB={maxFileMb.ToString(CultureInfo.InvariantCulture)}",
            $"--ONEDRIVE_GATEWAY_URL={gateway.Urls.Single()}",
            $"--ONEDRIVE_GRAPH_URL={graph.BaseUrl}"
        ], services => services.AddSingleton<IGraphTokenSource>(tokens));
        await app.StartAsync();
        host = new TestHost(app, gateway, graph, tokens, dataDirectory);
        if (selectRoot) host.Roots.Set(FakeGraph.DriveId, "samwise");
        return host;
    }

    public Task<McpClient> CreateMcpClientAsync() =>
        McpClient.CreateAsync(new HttpClientTransport(new HttpClientTransportOptions
        {
            Endpoint = new Uri(BaseUrl + "/mcp"),
            TransportMode = HttpTransportMode.StreamableHttp,
            AdditionalHeaders = new Dictionary<string, string> { ["X-Api-Key"] = ApiKey }
        }));

    public HttpClient CreateBrowser(string? password = AdminPassword)
    {
        var client = new HttpClient(new HttpClientHandler { AllowAutoRedirect = false }) { BaseAddress = new Uri(BaseUrl) };
        if (password is not null)
            client.DefaultRequestHeaders.Authorization =
                new AuthenticationHeaderValue("Basic", Convert.ToBase64String(Encoding.UTF8.GetBytes("admin:" + password)));
        return client;
    }

    public async ValueTask DisposeAsync()
    {
        await _app.DisposeAsync();
        await _gateway.DisposeAsync();
        await Graph.DisposeAsync();
        try { Directory.Delete(DataDirectory, recursive: true); } catch (IOException) { }
    }
}

public static class McpResults
{
    public static async Task<JsonElement> CallAsync(this McpClient client, string tool, Dictionary<string, object?> arguments)
    {
        var result = await client.CallToolAsync(tool, arguments);
        Assert.True(result.IsError != true, Text(result));
        return JsonDocument.Parse(Text(result)).RootElement;
    }

    public static async Task<string> ErrorAsync(this McpClient client, string tool, Dictionary<string, object?> arguments)
    {
        var result = await client.CallToolAsync(tool, arguments);
        Assert.True(result.IsError, "Expected an error but got: " + Text(result));
        return Text(result);
    }

    public static string Text(CallToolResult result) =>
        string.Concat(result.Content.OfType<TextContentBlock>().Select(block => block.Text));

    public static string[] Paths(this JsonElement listing) =>
        listing.GetProperty("items").EnumerateArray().Select(item => item.GetProperty("path").GetString()!).ToArray();
}
