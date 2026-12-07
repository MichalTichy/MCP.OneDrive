using System.Net.Http.Headers;
using System.Security.Cryptography;
using System.Text;
using ModelContextProtocol.AspNetCore;

namespace OneDriveMcp;

public static class App
{
    /// <param name="configureServices">Lets tests replace services (e.g. the token source) after the defaults are registered.</param>
    public static WebApplication Create(string[] args, Action<IServiceCollection>? configureServices = null)
    {
        var builder = WebApplication.CreateBuilder(args);
        var options = OneDriveOptions.FromConfiguration(builder.Configuration);

        // Base64 in a JSON-RPC body is ~4/3 of the file; the tools enforce the exact limit themselves.
        builder.WebHost.ConfigureKestrel(kestrel => kestrel.Limits.MaxRequestBodySize = options.MaxFileBytes * 2 + 1024 * 1024);
        builder.Services.AddSingleton(options);
        builder.Services.AddSingleton<RootStore>();
        builder.Services.AddSingleton<IGraphTokenSource, MsalTokenSource>();
        builder.Services.AddHttpClient<GraphClient>(client => client.Timeout = TimeSpan.FromMinutes(2));
        builder.Services.AddTransient<ScopedDrive>();
        builder.Services.AddHttpClient(DriveTools.GatewayClient, client => client.Timeout = TimeSpan.FromMinutes(2))
            .ConfigurePrimaryHttpMessageHandler(() => new HttpClientHandler { AllowAutoRedirect = false });
        builder.Services.AddMcpServer()
            .WithHttpTransport(transport => transport.SessionMode = HttpServerSessionMode.Stateless)
            .WithTools<DriveTools>();
        configureServices?.Invoke(builder.Services);

        var app = builder.Build();
        app.Use(async (context, next) =>
        {
            var request = context.Request;
            if (request.Path == "/health")
            {
                await next();
                return;
            }

            if (request.Path.StartsWithSegments("/mcp"))
            {
                if (SecretMatches(request.Headers["X-Api-Key"], options.McpApiKey))
                {
                    await next();
                    return;
                }
                context.Response.StatusCode = StatusCodes.Status401Unauthorized;
                await context.Response.WriteAsync("Missing or invalid X-Api-Key header.");
                return;
            }

            if (!SecretMatches(BasicPassword(request), options.AdminPassword))
            {
                context.Response.StatusCode = StatusCodes.Status401Unauthorized;
                context.Response.Headers.WWWAuthenticate = "Basic realm=\"OneDrive MCP\", charset=\"UTF-8\"";
                await context.Response.WriteAsync("Sign in with any user name and the admin password.");
                return;
            }

            // Browsers resend Basic credentials automatically, so refuse cross-site form posts.
            if (HttpMethods.IsPost(request.Method) && request.Headers["Sec-Fetch-Site"] == "cross-site")
            {
                context.Response.StatusCode = StatusCodes.Status403Forbidden;
                return;
            }
            await next();
        });

        app.MapGet("/health", () => Results.Ok(new { status = "ok" }));
        app.MapMcp("/mcp");
        AdminUi.Map(app);
        return app;
    }

    private static string? BasicPassword(HttpRequest request)
    {
        if (!AuthenticationHeaderValue.TryParse(request.Headers.Authorization, out var auth) ||
            !auth.Scheme.Equals("Basic", StringComparison.OrdinalIgnoreCase) || auth.Parameter is null)
            return null;
        try
        {
            var credentials = Encoding.UTF8.GetString(Convert.FromBase64String(auth.Parameter));
            return credentials[(credentials.IndexOf(':') + 1)..]; // any user name, password = admin password
        }
        catch (FormatException) { return null; }
    }

    private static bool SecretMatches(string? supplied, string expected) =>
        supplied is not null && CryptographicOperations.FixedTimeEquals(
            SHA256.HashData(Encoding.UTF8.GetBytes(supplied)), SHA256.HashData(Encoding.UTF8.GetBytes(expected)));
}
