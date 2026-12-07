using System.Text.Json;

namespace OneDriveMcp;

/// <summary>The one folder the MCP tools may touch, stored by ID so renaming or moving it does not break access.</summary>
public sealed record RootFolder(string DriveId, string ItemId, DateTimeOffset SelectedAt);

/// <summary>
/// Persists the root folder in <c>{dataDir}/root.json</c>. Only the admin UI writes it; no MCP tool can change it.
/// </summary>
public sealed class RootStore
{
    private static readonly JsonSerializerOptions Json = new(JsonSerializerDefaults.Web) { WriteIndented = true };
    private readonly string _path;
    private readonly Lock _lock = new();

    public RootStore(OneDriveOptions options)
    {
        Directory.CreateDirectory(options.DataDirectory);
        _path = Path.Combine(Path.GetFullPath(options.DataDirectory), "root.json");
    }

    public RootFolder? Get()
    {
        lock (_lock)
            return File.Exists(_path) ? JsonSerializer.Deserialize<RootFolder>(File.ReadAllText(_path), Json) : null;
    }

    public void Set(string driveId, string itemId)
    {
        lock (_lock)
        {
            File.WriteAllText(_path + ".tmp", JsonSerializer.Serialize(new RootFolder(driveId, itemId, DateTimeOffset.UtcNow), Json));
            File.Move(_path + ".tmp", _path, overwrite: true);
        }
    }

    public void Clear()
    {
        lock (_lock) File.Delete(_path);
    }
}
