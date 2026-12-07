using System.Globalization;
using ModelContextProtocol;

namespace OneDriveMcp;

public sealed record OneDriveOptions(
    string McpApiKey,
    string AdminPassword,
    string ClientId,
    string Tenant,
    string DataDirectory,
    long MaxFileBytes,
    Uri? GatewayFileBaseUrl,
    Uri GraphBaseUrl)
{
    /// <summary>Delegated scopes for a personal Microsoft account. MSAL adds offline_access/openid/profile itself.</summary>
    public string[] Scopes { get; init; } = ["Files.ReadWrite", "User.Read"];

    public string LimitText => $"{MaxFileBytes / 1024.0 / 1024.0:0.##} MB";

    public static OneDriveOptions FromConfiguration(IConfiguration config)
    {
        static string Required(IConfiguration config, string name) =>
            string.IsNullOrWhiteSpace(config[name]) ? throw new InvalidOperationException($"{name} must be set.") : config[name]!;

        var apiKey = Required(config, "ONEDRIVE_MCP_API_KEY");
        var adminPassword = Required(config, "ONEDRIVE_ADMIN_PASSWORD");
        if (apiKey == adminPassword)
            throw new InvalidOperationException("ONEDRIVE_MCP_API_KEY and ONEDRIVE_ADMIN_PASSWORD must be different secrets.");
        var gatewayUrl = config["ONEDRIVE_GATEWAY_URL"];

        return new OneDriveOptions(
            apiKey,
            adminPassword,
            config["ONEDRIVE_CLIENT_ID"]?.Trim() ?? "", // optional so the server can be deployed before the Entra app exists
            string.IsNullOrWhiteSpace(config["ONEDRIVE_TENANT"]) ? "consumers" : config["ONEDRIVE_TENANT"]!,
            config["ONEDRIVE_DATA_DIR"] ?? "/data",
            (long)(double.Parse(config["ONEDRIVE_MAX_FILE_MB"] ?? "25", CultureInfo.InvariantCulture) * 1024 * 1024),
            string.IsNullOrWhiteSpace(gatewayUrl) ? null : new Uri(gatewayUrl, UriKind.Absolute),
            new Uri((config["ONEDRIVE_GRAPH_URL"] ?? "https://graph.microsoft.com/v1.0").TrimEnd('/') + "/", UriKind.Absolute));
    }
}

/// <summary>Expected, user-facing failure. Derives from McpException so MCP clients see the message.</summary>
public sealed class DriveException(string message, int statusCode = StatusCodes.Status400BadRequest, string? graphCode = null)
    : McpException(message)
{
    public int StatusCode { get; } = statusCode;
    public string? GraphCode { get; } = graphCode;
}
