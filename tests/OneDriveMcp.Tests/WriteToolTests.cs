using System.Text;

namespace OneDriveMcp.Tests;

public sealed class WriteToolTests
{
    [Fact]
    public async Task WriteTextCreatesMissingFoldersAndCanBeReadBack()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();

        var saved = await client.CallAsync("onedrive_write_file", new()
        {
            ["path"] = "Reports/2026/Prosinec.md", ["textContent"] = "# Výkaz"
        });

        Assert.Equal("Reports/2026/Prosinec.md", saved.GetProperty("path").GetString());
        var reports = host.Graph.Find("samwise", "Reports")!;
        var year = host.Graph.Find(reports.Id, "2026")!;
        Assert.Equal("# Výkaz", Encoding.UTF8.GetString(host.Graph.Find(year.Id, "Prosinec.md")!.Content));
    }

    [Fact]
    public async Task ExistingFileNeedsOverwrite()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();

        var error = await client.ErrorAsync("onedrive_write_file", new() { ["path"] = "notes.md", ["textContent"] = "new" });
        Assert.Contains("already exists. Pass overwrite=true", error);
        Assert.Equal("# Notes", Encoding.UTF8.GetString(host.Graph["notes"].Content));

        await client.CallAsync("onedrive_write_file", new() { ["path"] = "notes.md", ["textContent"] = "new", ["overwrite"] = true });
        Assert.Equal("new", Encoding.UTF8.GetString(host.Graph["notes"].Content));
    }

    [Fact]
    public async Task WriteOverFolderIsRefused()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();

        var error = await client.ErrorAsync("onedrive_write_file", new() { ["path"] = "Projects", ["textContent"] = "x", ["overwrite"] = true });

        Assert.Contains("already exists and is not a file", error);
    }

    [Fact]
    public async Task WriteFromGatewayArtifactAndBase64()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();
        host.GatewayFile = [1, 2, 3, 4];

        await client.CallAsync("onedrive_write_file", new() { ["path"] = "report.xlsx", ["agentFileUrl"] = host.ArtifactUrl });
        await client.CallAsync("onedrive_write_file", new() { ["path"] = "small.bin", ["base64Content"] = Convert.ToBase64String([9, 8]) });

        Assert.Equal(new byte[] { 1, 2, 3, 4 }, host.Graph.Find("samwise", "report.xlsx")!.Content);
        Assert.Equal(new byte[] { 9, 8 }, host.Graph.Find("samwise", "small.bin")!.Content);
    }

    [Theory]
    [InlineData("none", "Supply exactly one of")]
    [InlineData("two", "Supply exactly one of")]
    [InlineData("badBase64", "not valid base64")]
    [InlineData("foreignUrl", "agentFileUrl must be")]
    [InlineData("unresolvedPath", "agentFileUrl must be")]
    [InlineData("root", "not the root itself")]
    [InlineData("escape", "is not a valid path")]
    public async Task WriteErrorsAreClearAndWriteNothing(string scenario, string expected)
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();
        var before = host.Graph.Requests;
        Dictionary<string, object?> arguments = scenario switch
        {
            "none" => new() { ["path"] = "a.txt" },
            "two" => new() { ["path"] = "a.txt", ["textContent"] = "x", ["base64Content"] = "eA==" },
            "badBase64" => new() { ["path"] = "a.txt", ["base64Content"] = "not base64!" },
            "foreignUrl" => new() { ["path"] = "a.txt", ["agentFileUrl"] = "http://example.com/_internal/mcp/artifacts/" + TestHost.ArtifactToken },
            "unresolvedPath" => new() { ["path"] = "a.txt", ["agentFileUrl"] = "./artifacts/a.txt" },
            "root" => new() { ["path"] = "", ["textContent"] = "x" },
            "escape" => new() { ["path"] = "../Private/a.txt", ["textContent"] = "x" },
            _ => throw new ArgumentOutOfRangeException(nameof(scenario))
        };

        Assert.Contains(expected, await client.ErrorAsync("onedrive_write_file", arguments));
        Assert.Null(host.Graph.Find("samwise", "a.txt"));
    }

    [Fact]
    public async Task WriteSizeLimitIsEnforced()
    {
        await using var host = await TestHost.StartAsync(maxFileMb: 1);
        await using var client = await host.CreateMcpClientAsync();
        host.GatewayFile = new byte[1024 * 1024 + 1];

        Assert.Contains("exceeds the 1 MB size limit",
            await client.ErrorAsync("onedrive_write_file", new() { ["path"] = "big.bin", ["agentFileUrl"] = host.ArtifactUrl }));
        Assert.Contains("exceeds the 1 MB size limit",
            await client.ErrorAsync("onedrive_write_file", new() { ["path"] = "big.bin", ["base64Content"] = Convert.ToBase64String(host.GatewayFile) }));
        Assert.Null(host.Graph.Find("samwise", "big.bin"));
    }

    [Fact]
    public async Task CreateFolderIsIdempotent()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();

        var first = await client.CallAsync("onedrive_create_folder", new() { ["path"] = "Archive/2026" });
        var second = await client.CallAsync("onedrive_create_folder", new() { ["path"] = "Archive/2026" });

        Assert.Equal("folder", first.GetProperty("type").GetString());
        Assert.Equal("Archive/2026", second.GetProperty("path").GetString());
        Assert.Single(host.Graph.Find("samwise", "Archive") is { } archive ? [archive] : Array.Empty<FakeGraph.FakeItem>());
    }

    [Fact]
    public async Task MoveRenamesAndMovesWithinRoot()
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();

        await client.CallAsync("onedrive_move_item", new() { ["path"] = "notes.md", ["destinationPath"] = "Archive/old-notes.md" });

        var archive = host.Graph.Find("samwise", "Archive")!;
        Assert.Equal(archive.Id, host.Graph["notes"].ParentId);
        Assert.Equal("old-notes.md", host.Graph["notes"].Name);
    }

    [Theory]
    [InlineData("notes.md", "../notes.md", "is not a valid path")]
    [InlineData("notes.md", "", "not the root itself")]
    [InlineData("", "x", "not the root itself")]
    [InlineData("Projects", "Projects/Sub/Projects", "must not be the item itself or inside it")]
    [InlineData("notes.md", "Projects/plan.txt", "already exists")]
    [InlineData("missing.md", "x.md", "Nothing exists at 'missing.md'")]
    [InlineData("Shared", "Moved", "shortcut to content outside")]
    public async Task MoveErrors(string path, string destination, string expected)
    {
        await using var host = await TestHost.StartAsync();
        await using var client = await host.CreateMcpClientAsync();

        var error = await client.ErrorAsync("onedrive_move_item", new() { ["path"] = path, ["destinationPath"] = destination });

        Assert.Contains(expected, error);
        Assert.Equal("notes.md", host.Graph["notes"].Name);
        Assert.Equal("samwise", host.Graph["notes"].ParentId);
    }
}
