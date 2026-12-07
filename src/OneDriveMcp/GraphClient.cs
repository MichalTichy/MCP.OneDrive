using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace OneDriveMcp;

/// <summary>The subset of a Graph driveItem the server uses.</summary>
public sealed record GraphItem(
    string Id,
    string Name,
    string? DriveId,
    string? ParentId,
    string? ParentPath,
    long Size,
    bool IsFolder,
    bool IsFile,
    int? ChildCount,
    string? MimeType,
    DateTimeOffset? LastModified,
    string? WebUrl,
    bool IsRemote)
{
    public static GraphItem Parse(JsonElement item)
    {
        static string? Str(JsonElement element, string name) =>
            element.ValueKind == JsonValueKind.Object && element.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.String
                ? value.GetString() : null;

        item.TryGetProperty("parentReference", out var parent);
        var isFolder = item.TryGetProperty("folder", out var folder);
        var isFile = item.TryGetProperty("file", out var file);
        return new GraphItem(
            Str(item, "id") ?? throw new DriveException("Microsoft Graph returned an item without an id.", StatusCodes.Status502BadGateway),
            Str(item, "name") ?? "",
            Str(parent, "driveId"),
            Str(parent, "id"),
            Str(parent, "path"),
            item.TryGetProperty("size", out var size) && size.ValueKind == JsonValueKind.Number ? size.GetInt64() : 0,
            isFolder,
            isFile,
            isFolder && folder.TryGetProperty("childCount", out var count) && count.ValueKind == JsonValueKind.Number ? count.GetInt32() : null,
            isFile ? Str(file, "mimeType") : null,
            Str(item, "lastModifiedDateTime") is { } modified ? DateTimeOffset.Parse(modified, System.Globalization.CultureInfo.InvariantCulture) : null,
            Str(item, "webUrl"),
            item.TryGetProperty("remoteItem", out _));
    }

    /// <summary>Human-readable full path in the drive, e.g. <c>/Documents/Samwise</c>; only for the admin UI.</summary>
    public string DisplayPath()
    {
        if (ParentId is null) return "/";
        var parent = ParentPath ?? "";
        var colon = parent.IndexOf(':');
        parent = colon >= 0 ? parent[(colon + 1)..] : "";
        return Uri.UnescapeDataString(parent).TrimEnd('/') + "/" + Name;
    }
}

/// <summary>Thin authenticated Microsoft Graph client. Graph errors become <see cref="DriveException"/>s.</summary>
public sealed class GraphClient(HttpClient http, IGraphTokenSource tokens, OneDriveOptions options)
{
    private const int MaxPageItems = 200;

    public static string ItemUrl(string driveId, string itemId) => $"drives/{Id(driveId)}/items/{Id(itemId)}";

    /// <summary>An item of the signed-in user's own drive; used only by the admin folder picker.</summary>
    public static string MyItemUrl(string? itemId) => string.IsNullOrEmpty(itemId) ? "me/drive/root" : $"me/drive/items/{Id(itemId)}";

    /// <summary>Address an item by a path relative to another item: <c>drives/{d}/items/{id}:/a/b</c>.</summary>
    public static string PathUrl(string driveId, string itemId, IReadOnlyList<string> segments) =>
        segments.Count == 0 ? ItemUrl(driveId, itemId) : ItemUrl(driveId, itemId) + ":/" + DrivePath.Escape(segments);

    public async Task<GraphItem> GetItemAsync(string relativeUrl, CancellationToken cancellationToken) =>
        GraphItem.Parse(await SendAsync(HttpMethod.Get, relativeUrl, null, cancellationToken));

    public Task<GraphItem> GetItemAsync(string driveId, string itemId, CancellationToken cancellationToken) =>
        GetItemAsync(ItemUrl(driveId, itemId), cancellationToken);

    /// <summary>Returns null instead of throwing when the item does not exist.</summary>
    public async Task<GraphItem?> TryGetItemAsync(string relativeUrl, CancellationToken cancellationToken)
    {
        try { return await GetItemAsync(relativeUrl, cancellationToken); }
        catch (DriveException exception) when (exception.StatusCode == StatusCodes.Status404NotFound) { return null; }
    }

    /// <summary>Reads a collection, following <c>@odata.nextLink</c> until <paramref name="maxItems"/> is reached.</summary>
    public async Task<(List<GraphItem> Items, bool Truncated)> GetCollectionAsync(
        string relativeUrl, int maxItems, CancellationToken cancellationToken)
    {
        var items = new List<GraphItem>();
        string? url = relativeUrl;
        while (url is not null)
        {
            var page = await SendAsync(HttpMethod.Get, url, null, cancellationToken);
            foreach (var value in page.GetProperty("value").EnumerateArray())
            {
                if (items.Count == maxItems) return (items, true);
                items.Add(GraphItem.Parse(value));
            }
            url = page.TryGetProperty("@odata.nextLink", out var next) ? next.GetString() : null;
        }
        return (items, false);
    }

    public static string Page(string relativeUrl) => relativeUrl + (relativeUrl.Contains('?') ? "&" : "?") + "$top=" + MaxPageItems;

    public async Task<GraphItem> SendItemAsync(HttpMethod method, string relativeUrl, HttpContent? content, CancellationToken cancellationToken) =>
        GraphItem.Parse(await SendAsync(method, relativeUrl, content, cancellationToken));

    public static HttpContent JsonBody(JsonObject body) => new StringContent(body.ToJsonString(), Encoding.UTF8, "application/json");

    /// <summary>Downloads file content. Graph redirects to a pre-authenticated URL; HttpClient drops the bearer token on redirect.</summary>
    public async Task<byte[]> DownloadAsync(string driveId, string itemId, long maxBytes, CancellationToken cancellationToken)
    {
        using var request = await CreateRequestAsync(HttpMethod.Get, ItemUrl(driveId, itemId) + "/content", null, cancellationToken);
        using var response = await http.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, cancellationToken);
        await EnsureSuccessAsync(response, cancellationToken);
        if (response.Content.Headers.ContentLength > maxBytes) throw TooLarge();

        await using var stream = await response.Content.ReadAsStreamAsync(cancellationToken);
        using var buffer = new MemoryStream();
        var chunk = new byte[81920];
        int read;
        while ((read = await stream.ReadAsync(chunk, cancellationToken)) > 0)
        {
            if (buffer.Length + read > maxBytes) throw TooLarge();
            buffer.Write(chunk, 0, read);
        }
        return buffer.ToArray();
    }

    public DriveException TooLarge() => new($"The file exceeds the {options.LimitText} size limit.", StatusCodes.Status413PayloadTooLarge);

    private async Task<JsonElement> SendAsync(HttpMethod method, string url, HttpContent? content, CancellationToken cancellationToken)
    {
        using var request = await CreateRequestAsync(method, url, content, cancellationToken);
        using var response = await http.SendAsync(request, cancellationToken);
        await EnsureSuccessAsync(response, cancellationToken);
        await using var stream = await response.Content.ReadAsStreamAsync(cancellationToken);
        return (await JsonDocument.ParseAsync(stream, cancellationToken: cancellationToken)).RootElement.Clone();
    }

    private async Task<HttpRequestMessage> CreateRequestAsync(HttpMethod method, string url, HttpContent? content, CancellationToken cancellationToken)
    {
        // nextLink URLs are absolute; never send the token anywhere except the configured Graph endpoint.
        var absolute = Uri.TryCreate(url, UriKind.Absolute, out var parsed) ? parsed : new Uri(options.GraphBaseUrl, url);
        if (!absolute.AbsoluteUri.StartsWith(options.GraphBaseUrl.AbsoluteUri, StringComparison.OrdinalIgnoreCase))
            throw new DriveException("Microsoft Graph returned a link outside the Graph endpoint.", StatusCodes.Status502BadGateway);

        var request = new HttpRequestMessage(method, absolute) { Content = content };
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", await tokens.GetAccessTokenAsync(cancellationToken));
        return request;
    }

    private static async Task EnsureSuccessAsync(HttpResponseMessage response, CancellationToken cancellationToken)
    {
        if (response.IsSuccessStatusCode) return;
        string? code = null, message = null;
        try
        {
            using var document = JsonDocument.Parse(await response.Content.ReadAsStringAsync(cancellationToken));
            var error = document.RootElement.GetProperty("error");
            code = error.TryGetProperty("code", out var c) ? c.GetString() : null;
            message = error.TryGetProperty("message", out var m) ? m.GetString() : null;
        }
        catch (Exception exception) when (exception is JsonException or KeyNotFoundException or InvalidOperationException) { }

        var status = (int)response.StatusCode;
        throw new DriveException(
            $"OneDrive request failed (HTTP {status}{(code is null ? "" : ", " + code)}){(message is null ? "." : ": " + message)}",
            status, code);
    }

    /// <summary>Escapes a drive or item ID for the URL path. OneDrive personal IDs contain '!', which Graph expects literally.</summary>
    private static string Id(string id) => Uri.EscapeDataString(id).Replace("%21", "!");
}
