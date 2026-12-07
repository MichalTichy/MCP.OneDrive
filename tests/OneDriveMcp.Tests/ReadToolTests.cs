using System.Text.Json;
using ModelContextProtocol.Protocol;

namespace OneDriveMcp.Tests;

public sealed class ReadToolTests
{
    [Fact]
    public async Task ExposesExactlyTheDocumentedToolsAndNoDelete()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();

        var tools = await client.ListToolsAsync();

        Assert.Equal(
            ["onedrive_create_folder", "onedrive_get_item", "onedrive_list_folder", "onedrive_move_item",
             "onedrive_read_file", "onedrive_search", "onedrive_write_file"],
            tools.Select(tool => tool.Name).Order());
    }

    [Fact]
    public async Task ListRootShowsOnlyRootContentWithoutShortcuts()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();

        var listing = await client.CallAsync("onedrive_list_folder", []);

        Assert.Equal("", listing.GetProperty("path").GetString());
        Assert.Equal("Samwise", listing.GetProperty("name").GetString());
        Assert.Equal(["Projects", "notes.md"], listing.Paths()); // folders first, shortcut "Shared" hidden
        var notes = listing.GetProperty("items")[1];
        Assert.Equal("file", notes.GetProperty("type").GetString());
        Assert.Equal("text/markdown", notes.GetProperty("mimeType").GetString());
    }

    [Theory]
    [InlineData("Projects")]
    [InlineData("/Projects/")]
    [InlineData("projects")]
    public async Task ListSubfolderReturnsRelativePaths(string path)
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();

        var listing = await client.CallAsync("onedrive_list_folder", new() { ["path"] = path });

        Assert.Equal(["Projects/plan.txt"], listing.Paths().Select(p => p.Replace("projects", "Projects")));
    }

    [Theory]
    [InlineData("..")]
    [InlineData("../Private")]
    [InlineData("Projects/../../Private")]
    [InlineData("./notes.md")]
    [InlineData("Projects//plan.txt")]
    [InlineData("..\\Private")]
    [InlineData("C:/Private")]
    public async Task TraversalIsRejectedBeforeCallingGraph(string path)
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();

        var error = await client.ErrorAsync("onedrive_list_folder", new() { ["path"] = path });

        Assert.Contains("is not a valid path inside the root folder", error);
    }

    [Fact]
    public async Task AbsoluteLookingPathStaysInsideRoot()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();

        // "/Private" is relative to the root folder, so it does not reach the drive's top-level Private folder.
        var error = await client.ErrorAsync("onedrive_read_file", new() { ["path"] = "/Private/secret notes.txt" });

        Assert.Contains("Nothing exists at 'Private/secret notes.txt'", error);
    }

    [Fact]
    public async Task ShortcutsAreRefused()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();

        var error = await client.ErrorAsync("onedrive_list_folder", new() { ["path"] = "Shared" });

        Assert.Contains("shortcut to content outside the root folder", error);
    }

    [Fact]
    public async Task ReadFileReturnsEmbeddedBlob()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();

        var result = await client.CallToolAsync("onedrive_read_file", new Dictionary<string, object?> { ["path"] = "Projects/plan.txt" });

        Assert.True(result.IsError != true, McpResults.Text(result));
        var blob = Assert.IsType<BlobResourceContents>(Assert.IsType<EmbeddedResourceBlock>(Assert.Single(result.Content)).Resource);
        Assert.Equal("plan notes"u8.ToArray(), blob.DecodedData.ToArray());
        Assert.Equal("artifact://onedrive/Projects/plan.txt", blob.Uri);
    }

    [Fact]
    public async Task ReadFolderOrTooLargeFileIsClearError()
    {
        await using var host = await TestHost.StartAsync(maxFileMb: 1);
        await using var client = await host.CreateMcpClientAsync();
        host.Graph.Add(null, "big.bin", "samwise", content: new byte[1024 * 1024 + 1]);

        Assert.Contains("is not a file", await client.ErrorAsync("onedrive_read_file", new() { ["path"] = "Projects" }));
        Assert.Contains("exceeds the 1 MB size limit", await client.ErrorAsync("onedrive_read_file", new() { ["path"] = "big.bin" }));
    }

    [Fact]
    public async Task GetItemReturnsMetadata()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();

        var item = await client.CallAsync("onedrive_get_item", new() { ["path"] = "notes.md" });

        Assert.Equal("notes.md", item.GetProperty("path").GetString());
        Assert.Equal(7, item.GetProperty("size").GetInt64());
        Assert.Equal("https://onedrive.example/notes", item.GetProperty("webUrl").GetString());
    }

    [Fact]
    public async Task SearchReturnsOnlyItemsInsideRootEvenWhenGraphIgnoresScope()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();
        host.Graph.SearchIgnoresScope = true; // returns "secret notes.txt" from /Private as well

        host.Graph.Add(null, "notes 2026.md", "projects");

        var results = await client.CallAsync("onedrive_search", new() { ["query"] = "notes" });

        Assert.Equal(["notes.md", "Projects/notes 2026.md"], results.Paths().OrderBy(p => p.Length).ToArray());
    }

    [Fact]
    public async Task SearchToleratesDifferentlyCasedIdsAndMissingParents()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();
        host.Graph.SearchIgnoresScope = true;
        host.Graph.QuirkySearchResults = true;
        host.Graph.Add(null, "notes orphan.md", "projects");
        host.Graph.Add(null, "notes orphan outside.md", "private");

        var results = await client.CallAsync("onedrive_search", new() { ["query"] = "notes" });

        Assert.Equal(["notes.md", "Projects/notes orphan.md"], results.Paths().OrderBy(p => p.Length).ToArray());
    }

    [Fact]
    public async Task SearchCanBeLimitedToSubfolder()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();
        host.Graph.SearchIgnoresScope = true;
        host.Graph.Add(null, "notes 2026.md", "projects");

        var results = await client.CallAsync("onedrive_search", new() { ["query"] = "notes", ["path"] = "Projects" });

        Assert.Equal(["Projects/notes 2026.md"], results.Paths());
    }

    [Fact]
    public async Task SearchEscapesQuotes()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();
        host.Graph.Add(null, "Michal's list.md", "samwise");

        var results = await client.CallAsync("onedrive_search", new() { ["query"] = "l's l" });

        Assert.Equal(["Michal's list.md"], results.Paths());
    }

    [Fact]
    public async Task MissingRootOrAccountIsClearError()
    {
        await using var host = await TestHost.StartAsync(selectRoot: false);
        await using var client = await host.CreateMcpClientAsync();

        Assert.Contains("No root folder is configured", await client.ErrorAsync("onedrive_list_folder", []));

        host.Roots.Set(FakeGraph.DriveId, "samwise");
        host.Tokens.Connected = false;
        Assert.Contains("No Microsoft account is connected", await client.ErrorAsync("onedrive_list_folder", []));
    }

    [Fact]
    public async Task DeletedRootIsClearError()
    {
        await using var host = await TestHost.StartAsync(selectRoot: false);
        await using var client = await host.CreateMcpClientAsync();
        host.Roots.Set(FakeGraph.DriveId, "does-not-exist");

        Assert.Contains("configured root folder no longer exists", await client.ErrorAsync("onedrive_list_folder", []));
    }

    [Fact]
    public async Task RenamedRootKeepsWorking()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();
        host.Graph["samwise"].Name = "Samwise (renamed)";
        host.Graph["samwise"].ParentId = "root";

        var listing = await client.CallAsync("onedrive_list_folder", []);

        Assert.Equal(["Projects", "notes.md"], listing.Paths());
    }

    [Fact]
    public void PathParsingNormalizesSlashes()
    {
        Assert.Empty(DrivePath.Parse(null));
        Assert.Empty(DrivePath.Parse(" / "));
        Assert.Equal(["a b", "č.md"], DrivePath.Parse("/a b/č.md/"));
        Assert.Equal("a%20b/%C4%8D.md", DrivePath.Escape(["a b", "č.md"]));
        Assert.Throws<DriveException>(() => DrivePath.Parse("a/ /b"));
        Assert.Throws<DriveException>(() => DrivePath.Parse("a/b?.md"));
    }

    [Fact]
    public void DisplayPathIsHumanReadable()
    {
        var item = GraphItem.Parse(JsonDocument.Parse(
            """{"id":"x","name":"Samwise","folder":{},"parentReference":{"driveId":"d","id":"p","path":"/drive/root:/My%20Documents"}}""").RootElement);

        Assert.Equal("/My Documents/Samwise", item.DisplayPath());
    }
}
