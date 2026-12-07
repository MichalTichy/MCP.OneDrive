using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Http;

namespace OneDriveMcp.Tests;

/// <summary>
/// In-memory stand-in for the Microsoft Graph OneDrive endpoints the server uses, including path addressing
/// (<c>items/{id}:/a/b:/content</c>), search, uploads, folder creation and PATCH moves.
/// <code>
/// /                          (drive root, id "root")
/// ├── Documents
/// │   └── Samwise            (configured root, id "samwise")
/// │       ├── notes.md
/// │       ├── Projects/plan.txt
/// │       └── Shared         (shortcut / remoteItem to another drive)
/// └── Private/secret notes.txt
/// </code>
/// </summary>
public sealed class FakeGraph : IAsyncDisposable
{
    public const string DriveId = "drive1";
    public const string Token = "test-token";

    private readonly WebApplication _app;
    private readonly Dictionary<string, FakeItem> _items = new(StringComparer.OrdinalIgnoreCase);
    private int _nextId;

    public sealed class FakeItem
    {
        public required string Id { get; init; }
        public required string Name { get; set; }
        public string? ParentId { get; set; }
        public bool IsFolder { get; init; }
        public bool IsRemote { get; init; }
        public byte[] Content { get; set; } = [];
    }

    private FakeGraph(WebApplication app)
    {
        _app = app;
        Add("root", "root", null, folder: true);
        var documents = Add("documents", "Documents", "root", folder: true);
        Add("samwise", "Samwise", documents.Id, folder: true);
        Add("notes", "notes.md", "samwise", content: "# Notes"u8.ToArray());
        Add("projects", "Projects", "samwise", folder: true);
        Add("plan", "plan.txt", "projects", content: "plan notes"u8.ToArray());
        Add("shared", "Shared", "samwise", folder: true, remote: true);
        Add("private", "Private", "root", folder: true);
        Add("secret", "secret notes.txt", "private", content: "secret"u8.ToArray());
    }

    public string BaseUrl => _app.Urls.Single();

    /// <summary>Simulates a Graph search that ignores the folder scope and returns matches from the whole drive.</summary>
    public bool SearchIgnoresScope { get; set; }

    /// <summary>Search results use upper-cased drive/parent IDs and sometimes omit the parent, as real Graph responses may.</summary>
    public bool QuirkySearchResults { get; set; }

    public int Requests { get; private set; }

    public FakeItem this[string id] => _items[id];

    public FakeItem? Find(string parentId, string name) =>
        _items.Values.FirstOrDefault(item => item.ParentId == parentId && item.Name.Equals(name, StringComparison.OrdinalIgnoreCase));

    public FakeItem Add(string? id, string name, string? parentId, bool folder = false, bool remote = false, byte[]? content = null)
    {
        var item = new FakeItem { Id = id ?? "item" + ++_nextId, Name = name, ParentId = parentId, IsFolder = folder, IsRemote = remote, Content = content ?? [] };
        _items[item.Id] = item;
        return item;
    }

    public static async Task<FakeGraph> StartAsync()
    {
        var app = WebApplication.Create();
        app.Urls.Add("http://127.0.0.1:0");
        var graph = new FakeGraph(app);
        app.Run(graph.HandleAsync);
        await app.StartAsync();
        return graph;
    }

    private async Task HandleAsync(HttpContext context)
    {
        Requests++;
        if (context.Request.Headers.Authorization != "Bearer " + Token)
        {
            await Error(context, 401, "InvalidAuthenticationToken", "Missing token");
            return;
        }

        var path = context.Request.Path.Value!;
        string baseId, rest;
        if (path.StartsWith("/me/drive/root")) (baseId, rest) = ("root", path["/me/drive/root".Length..]);
        else if (Regex.Match(path, "^/me/drive/items/([^/:]+)(.*)$") is { Success: true } mine) (baseId, rest) = (mine.Groups[1].Value, mine.Groups[2].Value);
        else if (Regex.Match(path, "^/drives/([^/]+)/(?:items/([^/:]+)|root)(.*)$") is { Success: true } match)
        {
            if (match.Groups[1].Value != DriveId)
            {
                await Error(context, 404, "itemNotFound", "Drive not found");
                return;
            }
            (baseId, rest) = (match.Groups[2].Success ? match.Groups[2].Value : "root", match.Groups[3].Value);
        }
        else
        {
            await Error(context, 400, "invalidRequest", "Unsupported URL " + path);
            return;
        }

        if (!_items.TryGetValue(baseId, out var item))
        {
            await Error(context, 404, "itemNotFound", "FakeItem not found");
            return;
        }

        // Path addressing: ":/a/b" or ":/a/b:/content".
        if (rest.StartsWith(":/"))
        {
            var inner = rest[2..];
            var colon = inner.IndexOf(':');
            var names = (colon < 0 ? inner : inner[..colon]).Split('/');
            rest = colon < 0 ? "" : inner[(colon + 1)..];
            if (rest == "/content" && HttpMethods.IsPut(context.Request.Method))
            {
                var parent = Resolve(item, names[..^1]);
                if (parent is null)
                {
                    await Error(context, 404, "itemNotFound", "Parent not found");
                    return;
                }
                await UploadAsync(context, parent, names[^1]);
                return;
            }
            item = Resolve(item, names);
            if (item is null)
            {
                await Error(context, 404, "itemNotFound", "FakeItem not found");
                return;
            }
        }

        var method = context.Request.Method;
        if (rest == "" && HttpMethods.IsGet(method)) await Json(context, Serialize(item));
        else if (rest == "" && HttpMethods.IsPatch(method)) await MoveAsync(context, item);
        else if (rest == "/children" && HttpMethods.IsGet(method))
            await Json(context, Collection(_items.Values.Where(child => child.ParentId == item.Id)));
        else if (rest == "/children" && HttpMethods.IsPost(method)) await CreateFolderAsync(context, item);
        else if (rest == "/content" && HttpMethods.IsGet(method)) await context.Response.Body.WriteAsync(item.Content);
        else if (Regex.Match(rest, "^/search\\(q='(.*)'\\)$") is { Success: true } search)
        {
            var query = search.Groups[1].Value.Replace("''", "'");
            var scope = SearchIgnoresScope ? _items["root"] : item;
            var hits = Collection(Descendants(scope).Where(found => found.Name.Contains(query, StringComparison.OrdinalIgnoreCase)));
            if (QuirkySearchResults)
                foreach (var hit in hits["value"]!.AsArray().Select(node => node!.AsObject()))
                {
                    var parent = hit["parentReference"]!.AsObject();
                    if (hit["name"]!.GetValue<string>().Contains("orphan")) hit.Remove("parentReference");
                    else
                    {
                        parent["driveId"] = DriveId.ToUpperInvariant();
                        parent["id"] = parent["id"]!.GetValue<string>().ToUpperInvariant();
                    }
                }
            await Json(context, hits);
        }
        else await Error(context, 400, "invalidRequest", $"Unsupported {method} {rest}");
    }

    private FakeItem? Resolve(FakeItem start, IEnumerable<string> names)
    {
        FakeItem? current = start;
        foreach (var name in names)
        {
            if (current is null || current.IsRemote) return null; // Graph cannot address into a shortcut by path here
            current = Find(current.Id, name);
        }
        return current;
    }

    private IEnumerable<FakeItem> Descendants(FakeItem folder) =>
        _items.Values.Where(child => child.ParentId == folder.Id).SelectMany(child => new[] { child }.Concat(Descendants(child)));

    private async Task UploadAsync(HttpContext context, FakeItem parent, string name)
    {
        using var buffer = new MemoryStream();
        await context.Request.Body.CopyToAsync(buffer);
        var existing = Find(parent.Id, name);
        if (existing is not null)
        {
            if (context.Request.Query["@microsoft.graph.conflictBehavior"] != "replace")
            {
                await Error(context, 409, "nameAlreadyExists", "Name already exists");
                return;
            }
            existing.Content = buffer.ToArray();
            await Json(context, Serialize(existing));
            return;
        }
        context.Response.StatusCode = 201;
        await Json(context, Serialize(Add(null, name, parent.Id, content: buffer.ToArray())));
    }

    private async Task CreateFolderAsync(HttpContext context, FakeItem parent)
    {
        var body = (await JsonNode.ParseAsync(context.Request.Body))!;
        var name = body["name"]!.GetValue<string>();
        if (Find(parent.Id, name) is not null)
        {
            await Error(context, 409, "nameAlreadyExists", "Name already exists");
            return;
        }
        context.Response.StatusCode = 201;
        await Json(context, Serialize(Add(null, name, parent.Id, folder: true)));
    }

    private async Task MoveAsync(HttpContext context, FakeItem item)
    {
        var body = (await JsonNode.ParseAsync(context.Request.Body))!;
        var name = body["name"]?.GetValue<string>() ?? item.Name;
        var parentId = body["parentReference"]?["id"]?.GetValue<string>() ?? item.ParentId!;
        if (Find(parentId, name) is { } clash && clash != item)
        {
            await Error(context, 409, "nameAlreadyExists", "Name already exists");
            return;
        }
        item.Name = name;
        item.ParentId = parentId;
        await Json(context, Serialize(item));
    }

    private JsonObject Collection(IEnumerable<FakeItem> items) =>
        new() { ["value"] = new JsonArray(items.Select(item => (JsonNode)Serialize(item)).ToArray()) };

    private JsonObject Serialize(FakeItem item)
    {
        var json = new JsonObject
        {
            ["id"] = item.Id,
            ["name"] = item.Name,
            ["size"] = item.Content.Length,
            ["lastModifiedDateTime"] = "2026-12-01T10:00:00Z",
            ["webUrl"] = "https://onedrive.example/" + item.Id,
            ["parentReference"] = item.ParentId is null
                ? new JsonObject { ["driveId"] = DriveId }
                : new JsonObject { ["driveId"] = DriveId, ["id"] = item.ParentId, ["path"] = "/drive/root:" + ParentPath(item) }
        };
        if (item.IsRemote) json["remoteItem"] = new JsonObject { ["id"] = "elsewhere", ["parentReference"] = new JsonObject { ["driveId"] = "other" } };
        if (item.IsFolder) json["folder"] = new JsonObject { ["childCount"] = _items.Values.Count(child => child.ParentId == item.Id) };
        else json["file"] = new JsonObject { ["mimeType"] = item.Name.EndsWith(".md") ? "text/markdown" : "application/octet-stream" };
        return json;
    }

    private string ParentPath(FakeItem item)
    {
        var names = new List<string>();
        for (var parent = _items[item.ParentId!]; parent.ParentId is not null; parent = _items[parent.ParentId])
            names.Insert(0, parent.Name);
        return names.Count == 0 ? "" : "/" + string.Join('/', names);
    }

    private static Task Json(HttpContext context, JsonNode body) =>
        context.Response.WriteAsJsonAsync(body, new JsonSerializerOptions());

    private static Task Error(HttpContext context, int status, string code, string message)
    {
        context.Response.StatusCode = status;
        return Json(context, new JsonObject { ["error"] = new JsonObject { ["code"] = code, ["message"] = message } });
    }

    public ValueTask DisposeAsync() => _app.DisposeAsync();
}
