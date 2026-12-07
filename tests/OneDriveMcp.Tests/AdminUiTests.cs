using System.Net;
using System.Text;

namespace OneDriveMcp.Tests;

public sealed class AdminUiTests
{
    private const string InitializeRequest =
        """{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2025-06-18","capabilities":{},"clientInfo":{"name":"t","version":"1"}}}""";

    [Theory]
    [InlineData(null)]
    [InlineData("wrong")]
    [InlineData(TestHost.ApiKey)] // the MCP key must not open the admin UI
    public async Task UiRequiresAdminPassword(string? password)
    {
        await using var host = await TestHost.StartAsync();
        using var browser = host.CreateBrowser(password);

        var response = await browser.GetAsync("/");

        Assert.Equal(HttpStatusCode.Unauthorized, response.StatusCode);
        Assert.Equal("Basic", response.Headers.WwwAuthenticate.Single().Scheme);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("wrong")]
    [InlineData(TestHost.AdminPassword)] // the admin password must not open MCP
    public async Task McpRequiresApiKey(string? key)
    {
        await using var host = await TestHost.StartAsync();
        using var http = new HttpClient();
        using var request = new HttpRequestMessage(HttpMethod.Post, host.BaseUrl + "/mcp")
        {
            Content = new StringContent(InitializeRequest, Encoding.UTF8, "application/json")
        };
        request.Headers.Accept.ParseAdd("application/json");
        request.Headers.Accept.ParseAdd("text/event-stream");
        if (key is not null) request.Headers.Add("X-Api-Key", key);

        Assert.Equal(HttpStatusCode.Unauthorized, (await http.SendAsync(request)).StatusCode);
    }

    [Fact]
    public async Task HealthIsAnonymous()
    {
        await using var host = await TestHost.StartAsync();
        using var http = new HttpClient();

        Assert.Equal(HttpStatusCode.OK, (await http.GetAsync(host.BaseUrl + "/health")).StatusCode);
    }

    [Fact]
    public async Task HomeShowsAccountRootAndPreview()
    {
        await using var host = await TestHost.StartAsync();
        using var browser = host.CreateBrowser();

        var html = await browser.GetStringAsync("/");

        Assert.Contains("owner@outlook.com", html);
        Assert.Contains("inside <b>/Documents/Samwise</b>", html);
        Assert.Contains("notes.md", html);
        Assert.DoesNotContain("secret", html);
    }

    [Fact]
    public async Task ConnectShowsDeviceCodeAndRefreshes()
    {
        await using var host = await TestHost.StartAsync(selectRoot: false);
        host.Tokens.Connected = false;
        using var browser = host.CreateBrowser();

        var post = await browser.PostAsync("/connect", null);
        var html = await browser.GetStringAsync("/");

        Assert.Equal(HttpStatusCode.Redirect, post.StatusCode);
        Assert.Equal(1, host.Tokens.SignInStarts);
        Assert.Contains("ABCD-EFGH", html);
        Assert.Contains("http-equiv=\"refresh\"", html);
        Assert.Contains("No root folder selected", html);
    }

    [Fact]
    public async Task BrowseAndSelectRoot()
    {
        await using var host = await TestHost.StartAsync(selectRoot: false);
        using var browser = host.CreateBrowser();

        var top = await browser.GetStringAsync("/browse");
        Assert.Contains("browse?id=documents", top);
        Assert.Contains("browse?id=private", top);
        Assert.Contains("Choosing it gives agents access to everything", top);

        var documents = await browser.GetStringAsync("/browse?id=documents");
        Assert.Contains("browse?id=samwise", documents);
        Assert.Contains("browse?id=root", documents); // Up

        var select = await browser.PostAsync("/root", new FormUrlEncodedContent(new Dictionary<string, string> { ["id"] = "samwise" }));
        Assert.Equal(HttpStatusCode.Redirect, select.StatusCode);
        Assert.Equal(FakeGraph.DriveId, host.Roots.Get()!.DriveId);
        Assert.Equal("samwise", host.Roots.Get()!.ItemId);
    }

    [Theory]
    [InlineData("notes")]   // a file
    [InlineData("shared")]  // a shortcut
    [InlineData("missing")]
    public async Task OnlyOwnFoldersCanBeRoot(string id)
    {
        await using var host = await TestHost.StartAsync(selectRoot: false);
        using var browser = host.CreateBrowser();

        var response = await browser.PostAsync("/root", new FormUrlEncodedContent(new Dictionary<string, string> { ["id"] = id }));

        Assert.Equal(HttpStatusCode.Redirect, response.StatusCode);
        Assert.Contains("error=", response.Headers.Location!.OriginalString);
        Assert.Null(host.Roots.Get());
    }

    [Fact]
    public async Task ClearAndDisconnect()
    {
        await using var host = await TestHost.StartAsync();
        using var browser = host.CreateBrowser();

        await browser.PostAsync("/root/clear", null);
        await browser.PostAsync("/disconnect", null);

        Assert.Null(host.Roots.Get());
        Assert.False(host.Tokens.Connected);
    }

    [Fact]
    public async Task CrossSitePostsAreRefused()
    {
        await using var host = await TestHost.StartAsync();
        using var browser = host.CreateBrowser();
        browser.DefaultRequestHeaders.Add("Sec-Fetch-Site", "cross-site");

        var response = await browser.PostAsync("/root/clear", null);

        Assert.Equal(HttpStatusCode.Forbidden, response.StatusCode);
        Assert.NotNull(host.Roots.Get());
    }
}

public sealed class MissingClientIdTests
{
    [Fact]
    public async Task ServerRunsWithoutClientIdAndExplainsWhatIsMissing()
    {
        var options = new OneDriveOptions("k", "p", "", "consumers",
            Path.Combine(Path.GetTempPath(), "onedrive-mcp-tests-" + Guid.NewGuid().ToString("N")), 1024, null, new Uri("http://127.0.0.1/"));
        var tokens = new MsalTokenSource(options);

        var state = await tokens.GetStateAsync();
        await tokens.StartSignInAsync(CancellationToken.None);

        Assert.False(state.Connected);
        Assert.Contains("ONEDRIVE_CLIENT_ID is not configured", state.Error);
        var error = await Assert.ThrowsAsync<DriveException>(() => tokens.GetAccessTokenAsync(CancellationToken.None));
        Assert.Contains("ONEDRIVE_CLIENT_ID is not configured", error.Message);
    }
}
