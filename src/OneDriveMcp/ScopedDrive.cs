using System.Text.Json.Nodes;

namespace OneDriveMcp;

/// <summary>Paths are always relative to the configured root folder, '/'-separated, with no '.' or '..' segments.</summary>
public static class DrivePath
{
    private const string ForbiddenCharacters = "\"*:<>?\\|";

    public static string[] Parse(string? path, string parameterName = "path")
    {
        var trimmed = (path ?? "").Trim().Trim('/');
        if (trimmed.Length == 0) return [];
        var segments = trimmed.Split('/');
        foreach (var segment in segments)
        {
            if (segment.Length is 0 or > 255 || segment.Trim().Length == 0 || segment is "." or ".." ||
                segment.Any(c => char.IsControl(c) || ForbiddenCharacters.Contains(c)))
                throw new DriveException(
                    $"{parameterName} '{path}' is not a valid path inside the root folder. Use folder and file names separated by '/', " +
                    "without '.', '..', empty segments or the characters \" * : < > ? \\ |.");
        }
        return segments;
    }

    public static string Join(IEnumerable<string> segments) => string.Join('/', segments);

    public static string Escape(IEnumerable<string> segments) => string.Join('/', segments.Select(Uri.EscapeDataString));
}

public sealed record DriveEntry(
    string Path, string Name, string Type, long Size, string? MimeType, int? ChildCount, DateTimeOffset? LastModified, string? WebUrl)
{
    public static DriveEntry From(GraphItem item, string path) => new(
        path, item.Name, item.IsFolder ? "folder" : item.IsFile ? "file" : "other",
        item.Size, item.MimeType, item.ChildCount, item.LastModified, item.WebUrl);
}

public sealed record FolderListing(string Path, string Name, IReadOnlyList<DriveEntry> Items, bool Truncated);

public sealed record SearchResults(string Query, string Path, IReadOnlyList<DriveEntry> Items, bool Truncated);

/// <summary>
/// Every OneDrive operation the MCP tools can perform, confined to the root folder chosen in the admin UI.
/// The confinement is enforced here: the Microsoft token itself can reach the whole personal OneDrive.
/// <list type="bullet">
/// <item>Tools address items only by validated relative paths, resolved by Graph relative to the root item ID.</item>
/// <item>Resolved items must be on the root's drive and must not be shortcuts (remote items) to other content.</item>
/// <item>Search results are re-checked by walking their parent chain up to the root; anything else is dropped.</item>
/// </list>
/// </summary>
public sealed class ScopedDrive(GraphClient graph, RootStore roots, OneDriveOptions options, ILogger<ScopedDrive> logger)
{
    private const int MaxListItems = 1000;
    private const int MaxAncestorDepth = 64;

    /// <summary><paramref name="RootId"/> is the stored ID; <paramref name="CanonicalRootId"/> is what Graph returns for it now.</summary>
    private sealed record Scope(string DriveId, string RootId, string CanonicalRootId)
    {
        public bool IsRoot(string? id) => SameId(id, RootId) || SameId(id, CanonicalRootId);
        public bool IsForeignDrive(string? driveId) => driveId is not null && !SameId(driveId, DriveId);
    }

    /// <summary>OneDrive personal IDs are not consistently cased across Graph responses.</summary>
    private static bool SameId(string? a, string? b) => a is not null && b is not null && string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    public async Task<FolderListing> ListAsync(string? path, CancellationToken cancellationToken)
    {
        var scope = await GetScopeAsync(cancellationToken);
        var (folder, segments) = await ResolveAsync(scope, path, cancellationToken);
        if (!folder.IsFolder) throw new DriveException($"'{DrivePath.Join(segments)}' is a file, not a folder.");

        var (children, truncated) = await graph.GetCollectionAsync(
            GraphClient.Page(GraphClient.ItemUrl(scope.DriveId, folder.Id) + "/children"), MaxListItems, cancellationToken);
        var entries = children
            .Where(child => !child.IsRemote)
            .OrderByDescending(child => child.IsFolder).ThenBy(child => child.Name, StringComparer.CurrentCultureIgnoreCase)
            .Select(child => DriveEntry.From(child, DrivePath.Join([.. segments, child.Name])))
            .ToList();
        return new FolderListing(DrivePath.Join(segments), segments.Length == 0 ? folder.Name : segments[^1], entries, truncated);
    }

    public async Task<DriveEntry> GetAsync(string? path, CancellationToken cancellationToken)
    {
        var scope = await GetScopeAsync(cancellationToken);
        var (item, segments) = await ResolveAsync(scope, path, cancellationToken);
        return DriveEntry.From(item, DrivePath.Join(segments));
    }

    public async Task<SearchResults> SearchAsync(string query, string? path, int limit, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(query)) throw new DriveException("query must not be empty.");
        limit = Math.Clamp(limit, 1, 100);
        var scope = await GetScopeAsync(cancellationToken);
        var (folder, segments) = await ResolveAsync(scope, path, cancellationToken);
        if (!folder.IsFolder) throw new DriveException($"'{DrivePath.Join(segments)}' is a file, not a folder.");

        var search = $"/search(q='{Uri.EscapeDataString(query.Trim().Replace("'", "''"))}')";
        // Search is scoped to the folder, but results are still verified below; never trust the scope alone.
        var (hits, truncated) = await graph.GetCollectionAsync(
            GraphClient.Page(GraphClient.ItemUrl(scope.DriveId, folder.Id) + search), limit * 4, cancellationToken);

        var prefix = DrivePath.Join(segments);
        var ancestors = new Dictionary<string, GraphItem>();
        var results = new List<DriveEntry>();
        foreach (var found in hits)
        {
            var hit = found;
            if (hit.IsRemote || scope.IsRoot(hit.Id) || scope.IsForeignDrive(hit.DriveId))
            {
                logger.LogInformation("Search hit {Id} skipped: remote={Remote}, driveId={DriveId}", hit.Id, hit.IsRemote, hit.DriveId);
                continue;
            }
            // Some search results carry an incomplete parentReference; the item itself has the full one.
            if (hit.ParentId is null)
                hit = await graph.TryGetItemAsync(GraphClient.ItemUrl(scope.DriveId, hit.Id), cancellationToken) ?? hit;
            var relative = await RelativePathAsync(scope, hit, ancestors, cancellationToken);
            if (relative is null)
            {
                logger.LogInformation("Search hit {Id} (parent {ParentId}) dropped: not inside the root folder", hit.Id, hit.ParentId);
                continue;
            }
            if (prefix.Length > 0 && !relative.StartsWith(prefix + "/", StringComparison.OrdinalIgnoreCase)) continue;
            if (results.Count == limit) { truncated = true; break; }
            results.Add(DriveEntry.From(hit, relative));
        }
        return new SearchResults(query, prefix, results, truncated);
    }

    public async Task<(DriveEntry Entry, byte[] Content)> ReadAsync(string? path, CancellationToken cancellationToken)
    {
        var scope = await GetScopeAsync(cancellationToken);
        var (item, segments) = await ResolveAsync(scope, path, cancellationToken);
        if (!item.IsFile) throw new DriveException($"'{DrivePath.Join(segments)}' is not a file.");
        if (item.Size > options.MaxFileBytes) throw graph.TooLarge();
        var content = await graph.DownloadAsync(scope.DriveId, item.Id, options.MaxFileBytes, cancellationToken);
        return (DriveEntry.From(item, DrivePath.Join(segments)), content);
    }

    public async Task<DriveEntry> WriteAsync(string? path, byte[] content, bool overwrite, CancellationToken cancellationToken)
    {
        if (content.LongLength > options.MaxFileBytes) throw graph.TooLarge();
        var scope = await GetScopeAsync(cancellationToken);
        var segments = RequireNonRoot(path);

        var existing = await graph.TryGetItemAsync(GraphClient.PathUrl(scope.DriveId, scope.RootId, segments), cancellationToken);
        if (existing is not null)
        {
            EnsureInside(scope, existing, segments);
            if (!existing.IsFile) throw new DriveException($"'{DrivePath.Join(segments)}' already exists and is not a file.");
            if (!overwrite)
                throw new DriveException($"'{DrivePath.Join(segments)}' already exists. Pass overwrite=true to replace it " +
                                         "(OneDrive keeps the previous version in its version history).", StatusCodes.Status409Conflict);
        }

        var parent = await EnsureFolderAsync(scope, segments[..^1], cancellationToken);
        var url = GraphClient.ItemUrl(scope.DriveId, parent.Id) + ":/" + Uri.EscapeDataString(segments[^1]) +
                  ":/content?@microsoft.graph.conflictBehavior=" + (overwrite ? "replace" : "fail");
        var body = new ByteArrayContent(content);
        body.Headers.ContentType = new("application/octet-stream");
        var saved = await graph.SendItemAsync(HttpMethod.Put, url, body, cancellationToken);
        return DriveEntry.From(saved, DrivePath.Join(segments));
    }

    public async Task<DriveEntry> CreateFolderAsync(string? path, CancellationToken cancellationToken)
    {
        var scope = await GetScopeAsync(cancellationToken);
        var segments = RequireNonRoot(path);
        return DriveEntry.From(await EnsureFolderAsync(scope, segments, cancellationToken), DrivePath.Join(segments));
    }

    public async Task<DriveEntry> MoveAsync(string? path, string? destinationPath, CancellationToken cancellationToken)
    {
        var scope = await GetScopeAsync(cancellationToken);
        var source = RequireNonRoot(path);
        var destination = RequireNonRoot(destinationPath, "destinationPath");
        if (destination.Length >= source.Length && destination.Take(source.Length).SequenceEqual(source, StringComparer.OrdinalIgnoreCase))
            throw new DriveException("destinationPath must not be the item itself or inside it.");

        var (item, _) = await ResolveAsync(scope, path, cancellationToken);
        if (await graph.TryGetItemAsync(GraphClient.PathUrl(scope.DriveId, scope.RootId, destination), cancellationToken) is not null)
            throw new DriveException($"'{DrivePath.Join(destination)}' already exists.", StatusCodes.Status409Conflict);

        var parent = await EnsureFolderAsync(scope, destination[..^1], cancellationToken);
        var body = new JsonObject
        {
            ["name"] = destination[^1],
            ["parentReference"] = new JsonObject { ["id"] = parent.Id },
            ["@microsoft.graph.conflictBehavior"] = "fail"
        };
        var moved = await graph.SendItemAsync(HttpMethod.Patch, GraphClient.ItemUrl(scope.DriveId, item.Id), GraphClient.JsonBody(body), cancellationToken);
        return DriveEntry.From(moved, DrivePath.Join(destination));
    }

    private async Task<Scope> GetScopeAsync(CancellationToken cancellationToken)
    {
        var root = roots.Get() ?? throw new DriveException(
            "No root folder is configured. An administrator must choose one in the OneDrive MCP web UI.", StatusCodes.Status503ServiceUnavailable);
        var item = await graph.TryGetItemAsync(GraphClient.ItemUrl(root.DriveId, root.ItemId), cancellationToken);
        if (item is null || !item.IsFolder)
            throw new DriveException("The configured root folder no longer exists. An administrator must choose a new one in the OneDrive MCP web UI.",
                StatusCodes.Status503ServiceUnavailable);
        return new Scope(root.DriveId, root.ItemId, item.Id);
    }

    private async Task<(GraphItem Item, string[] Segments)> ResolveAsync(Scope scope, string? path, CancellationToken cancellationToken)
    {
        var segments = DrivePath.Parse(path);
        var item = await graph.TryGetItemAsync(GraphClient.PathUrl(scope.DriveId, scope.RootId, segments), cancellationToken)
            ?? throw new DriveException($"Nothing exists at '{DrivePath.Join(segments)}' in the root folder.", StatusCodes.Status404NotFound);
        EnsureInside(scope, item, segments);
        return (item, segments);
    }

    private static void EnsureInside(Scope scope, GraphItem item, string[] segments)
    {
        if (item.IsRemote || scope.IsForeignDrive(item.DriveId))
            throw new DriveException($"'{DrivePath.Join(segments)}' is a shortcut to content outside the root folder and cannot be used.",
                StatusCodes.Status403Forbidden);
    }

    private static string[] RequireNonRoot(string? path, string parameterName = "path")
    {
        var segments = DrivePath.Parse(path, parameterName);
        return segments.Length > 0 ? segments : throw new DriveException($"{parameterName} must name an item inside the root folder, not the root itself.");
    }

    /// <summary>Returns the folder at <paramref name="segments"/>, creating missing folders one level at a time.</summary>
    private async Task<GraphItem> EnsureFolderAsync(Scope scope, string[] segments, CancellationToken cancellationToken)
    {
        var current = await graph.GetItemAsync(scope.DriveId, scope.RootId, cancellationToken);
        for (var depth = 1; depth <= segments.Length; depth++)
        {
            var prefix = segments[..depth];
            var existing = await graph.TryGetItemAsync(GraphClient.PathUrl(scope.DriveId, scope.RootId, prefix), cancellationToken);
            if (existing is not null)
            {
                EnsureInside(scope, existing, prefix);
                if (!existing.IsFolder) throw new DriveException($"'{DrivePath.Join(prefix)}' exists and is not a folder.");
                current = existing;
                continue;
            }

            var body = new JsonObject
            {
                ["name"] = segments[depth - 1],
                ["folder"] = new JsonObject(),
                ["@microsoft.graph.conflictBehavior"] = "fail"
            };
            current = await graph.SendItemAsync(HttpMethod.Post, GraphClient.ItemUrl(scope.DriveId, current.Id) + "/children",
                GraphClient.JsonBody(body), cancellationToken);
        }
        return current;
    }

    /// <summary>Walks parent IDs up to the root. Returns the path relative to the root, or null when the item is outside it.</summary>
    private async Task<string?> RelativePathAsync(
        Scope scope, GraphItem item, Dictionary<string, GraphItem> cache, CancellationToken cancellationToken)
    {
        var names = new List<string> { item.Name };
        var parentId = item.ParentId;
        for (var depth = 0; depth < MaxAncestorDepth && parentId is not null; depth++)
        {
            if (scope.IsRoot(parentId))
            {
                names.Reverse();
                return DrivePath.Join(names);
            }
            if (!cache.TryGetValue(parentId, out var parent))
            {
                parent = await graph.TryGetItemAsync(
                    GraphClient.ItemUrl(scope.DriveId, parentId) + "?$select=id,name,parentReference,folder,remoteItem", cancellationToken);
                if (parent is null) return null;
                cache[parentId] = parent;
            }
            if (scope.IsRoot(parent.Id)) // the reference may use a different ID form than the stored root
            {
                names.Reverse();
                return DrivePath.Join(names);
            }
            if (parent.IsRemote || scope.IsForeignDrive(parent.DriveId)) return null;
            names.Add(parent.Name);
            parentId = parent.ParentId;
        }
        return null;
    }
}
