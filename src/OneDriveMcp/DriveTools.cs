using System.ComponentModel;
using System.Text;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace OneDriveMcp;

[McpServerToolType]
public sealed class DriveTools(ScopedDrive drive, OneDriveOptions options, IHttpClientFactory httpClientFactory)
{
    public const string GatewayClient = "gateway";
    private const string GatewayArtifactPath = "/_internal/mcp/artifacts/";
    private const string PathHelp = "Path relative to the OneDrive root folder, '/'-separated, e.g. 'Projects/plan.md'.";

    [McpServerTool(Name = "onedrive_list_folder", ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("List the files and subfolders of a folder inside the OneDrive root folder. " +
                 "All paths are relative to that root; an empty path lists the root itself. Nothing outside the root is reachable.")]
    public Task<FolderListing> ListFolder(
        [Description("Folder path relative to the root; empty for the root folder.")] string? path = null,
        CancellationToken cancellationToken = default) =>
        drive.ListAsync(path, cancellationToken);

    [McpServerTool(Name = "onedrive_search", ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Search file and folder names and contents inside the OneDrive root folder (or one of its subfolders). " +
                 "Returns matching items with their paths relative to the root.")]
    public Task<SearchResults> Search(
        [Description("Search text.")] string query,
        [Description("Optional folder path relative to the root to limit the search; empty searches the whole root.")] string? path = null,
        [Description("Maximum number of results, 1-100. Default 25.")] int limit = 25,
        CancellationToken cancellationToken = default) =>
        drive.SearchAsync(query, path, limit, cancellationToken);

    [McpServerTool(Name = "onedrive_get_item", ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Get metadata (type, size, MIME type, last modified, web URL) of one file or folder inside the OneDrive root folder.")]
    public Task<DriveEntry> GetItem(
        [Description(PathHelp)] string path,
        CancellationToken cancellationToken = default) =>
        drive.GetAsync(path, cancellationToken);

    [McpServerTool(Name = "onedrive_read_file", ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Download a file from inside the OneDrive root folder. Codex Gateway places the file into the agent's run workspace " +
                 "and returns its local path and an agentFileUrl, which can be passed on, e.g. as an e-mail attachment.")]
    public async Task<CallToolResult> ReadFile(
        [Description(PathHelp)] string path,
        CancellationToken cancellationToken = default)
    {
        var (entry, content) = await drive.ReadAsync(path, cancellationToken);
        return new CallToolResult
        {
            Content =
            [
                new EmbeddedResourceBlock
                {
                    Resource = BlobResourceContents.FromBytes(
                        content,
                        "artifact://onedrive/" + DrivePath.Escape(entry.Path.Split('/')),
                        entry.MimeType ?? "application/octet-stream")
                }
            ]
        };
    }

    [McpServerTool(Name = "onedrive_write_file", ReadOnly = false, Destructive = true, Idempotent = false, OpenWorld = false)]
    [Description("Create or replace a file inside the OneDrive root folder. Missing parent folders are created. " +
                 "Supply exactly one of agentFileUrl (preferred for generated files: pass the ./artifacts/... path; Codex Gateway " +
                 "replaces it with a short-lived URL that this server downloads), textContent (UTF-8 text) or base64Content (small binary files). " +
                 "An existing file is only replaced with overwrite=true; OneDrive keeps the previous version in its version history.")]
    public async Task<DriveEntry> WriteFile(
        [Description(PathHelp + " Includes the file name.")] string path,
        [Description("Path ./artifacts/<file> of a generated file (Gateway converts it to a download URL), or such a Gateway artifact URL.")] string? agentFileUrl = null,
        [Description("File content as UTF-8 text, e.g. Markdown or CSV.")] string? textContent = null,
        [Description("File content as base64. Only for small files; prefer agentFileUrl.")] string? base64Content = null,
        [Description("Replace the file if it already exists. Default false.")] bool overwrite = false,
        CancellationToken cancellationToken = default)
    {
        var sources = new[] { agentFileUrl, textContent, base64Content }.Count(value => value is not null);
        if (sources != 1) throw new DriveException("Supply exactly one of agentFileUrl, textContent or base64Content.");

        byte[] content;
        if (textContent is not null)
        {
            content = Encoding.UTF8.GetBytes(textContent);
        }
        else if (base64Content is not null)
        {
            if (base64Content.Length > (options.MaxFileBytes + 2) / 3 * 4 + 4) throw TooLarge();
            try { content = Convert.FromBase64String(base64Content); }
            catch (FormatException) { throw new DriveException("base64Content is not valid base64."); }
        }
        else
        {
            content = await DownloadAgentFileAsync(agentFileUrl!, cancellationToken);
        }

        return await drive.WriteAsync(path, content, overwrite, cancellationToken);
    }

    [McpServerTool(Name = "onedrive_create_folder", ReadOnly = false, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Create a folder (and any missing parent folders) inside the OneDrive root folder. Returns the existing folder if it already exists.")]
    public Task<DriveEntry> CreateFolder(
        [Description(PathHelp)] string path,
        CancellationToken cancellationToken = default) =>
        drive.CreateFolderAsync(path, cancellationToken);

    [McpServerTool(Name = "onedrive_move_item", ReadOnly = false, Destructive = false, Idempotent = false, OpenWorld = false)]
    [Description("Rename and/or move a file or folder within the OneDrive root folder. destinationPath is the full new path " +
                 "including the new name; missing destination folders are created. Fails if the destination already exists.")]
    public Task<DriveEntry> MoveItem(
        [Description("Current path relative to the root.")] string path,
        [Description("New path relative to the root, including the name, e.g. 'Archive/2026/plan.md'.")] string destinationPath,
        CancellationToken cancellationToken = default) =>
        drive.MoveAsync(path, destinationPath, cancellationToken);

    private DriveException TooLarge() => new($"The file exceeds the {options.LimitText} size limit.", StatusCodes.Status413PayloadTooLarge);

    /// <summary>Only run-scoped Gateway artifact URLs are accepted, so the server cannot be used to fetch arbitrary URLs.</summary>
    private async Task<byte[]> DownloadAgentFileAsync(string agentFileUrl, CancellationToken cancellationToken)
    {
        var origin = options.GatewayFileBaseUrl
            ?? throw new DriveException("agentFileUrl is not enabled: ONEDRIVE_GATEWAY_URL is not configured. Use textContent or base64Content.");
        if (!Uri.TryCreate(agentFileUrl, UriKind.Absolute, out var url) ||
            url.Scheme != origin.Scheme || url.Authority != origin.Authority ||
            url.UserInfo.Length != 0 || url.Query.Length != 0 || url.Fragment.Length != 0 ||
            !url.AbsolutePath.StartsWith(GatewayArtifactPath, StringComparison.Ordinal) ||
            url.AbsolutePath[GatewayArtifactPath.Length..] is not { Length: 43 } token ||
            token.Any(c => !char.IsAsciiLetterOrDigit(c) && c is not '-' and not '_'))
            throw new DriveException("agentFileUrl must be a ./artifacts/... path converted by Codex Gateway into its run-scoped artifact URL.");

        using var response = await httpClientFactory.CreateClient(GatewayClient)
            .GetAsync(url, HttpCompletionOption.ResponseHeadersRead, cancellationToken);
        if (!response.IsSuccessStatusCode)
            throw new DriveException($"The agent file could not be downloaded (HTTP {(int)response.StatusCode}). The URL may have expired.");
        if (response.Content.Headers.ContentLength > options.MaxFileBytes) throw TooLarge();

        await using var stream = await response.Content.ReadAsStreamAsync(cancellationToken);
        using var buffer = new MemoryStream();
        var chunk = new byte[81920];
        int read;
        while ((read = await stream.ReadAsync(chunk, cancellationToken)) > 0)
        {
            if (buffer.Length + read > options.MaxFileBytes) throw TooLarge();
            buffer.Write(chunk, 0, read);
        }

        var bytes = buffer.ToArray();
        if (response.Headers.TryGetValues("X-Content-SHA256", out var values) && values.FirstOrDefault() is { } expected &&
            !string.Equals(expected, Convert.ToHexStringLower(System.Security.Cryptography.SHA256.HashData(bytes)), StringComparison.OrdinalIgnoreCase))
            throw new DriveException("The downloaded agent file failed its SHA-256 integrity check.");
        return bytes;
    }
}
