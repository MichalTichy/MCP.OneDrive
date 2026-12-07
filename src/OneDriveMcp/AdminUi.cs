using System.Net;
using System.Text;

namespace OneDriveMcp;

/// <summary>
/// Small server-rendered admin UI: connect the Microsoft account, pick the root folder, preview what agents can see.
/// Protected by HTTP Basic with ONEDRIVE_ADMIN_PASSWORD (see <see cref="App"/>); the MCP API key does not open it.
/// </summary>
public static class AdminUi
{
    private const int PreviewItems = 50;

    public static void Map(WebApplication app)
    {
        app.MapGet("/", (HttpContext context, IGraphTokenSource tokens, RootStore roots, GraphClient graph, ScopedDrive drive) =>
            HomeAsync(tokens, roots, graph, drive, context.Request.Query["error"], context.RequestAborted));

        app.MapPost("/connect", async (IGraphTokenSource tokens, CancellationToken cancellationToken) =>
        {
            await tokens.StartSignInAsync(cancellationToken);
            return Results.Redirect("./");
        });

        app.MapPost("/disconnect", async (IGraphTokenSource tokens) =>
        {
            await tokens.DisconnectAsync();
            return Results.Redirect("./");
        });

        app.MapGet("/browse", BrowseAsync);

        app.MapPost("/root", async (HttpRequest request, RootStore roots, GraphClient graph, CancellationToken cancellationToken) =>
        {
            var form = await request.ReadFormAsync(cancellationToken);
            try
            {
                var item = await graph.GetItemAsync(GraphClient.MyItemUrl(form["id"].ToString()), cancellationToken);
                if (!item.IsFolder || item.IsRemote)
                    return Redirect("Only a folder of your own OneDrive can be the root folder (not a file or a shared shortcut).");
                var driveId = item.DriveId ?? (await graph.GetItemAsync("me/drive/root", cancellationToken)).DriveId
                    ?? throw new DriveException("Microsoft Graph did not return the drive ID.", StatusCodes.Status502BadGateway);
                roots.Set(driveId, item.Id);
                return Results.Redirect("./");
            }
            catch (DriveException exception)
            {
                return Redirect(exception.Message);
            }
        });

        app.MapPost("/root/clear", (RootStore roots) =>
        {
            roots.Clear();
            return Results.Redirect("../");
        });
    }

    private static IResult Redirect(string error) => Results.Redirect("./?error=" + Uri.EscapeDataString(error));

    private static async Task<IResult> HomeAsync(
        IGraphTokenSource tokens, RootStore roots, GraphClient graph, ScopedDrive drive, string? error, CancellationToken cancellationToken)
    {
        var state = await tokens.GetStateAsync();
        var html = new StringBuilder();

        html.Append("<section><h2>Microsoft account</h2>");
        html.Append(state.Connected
            ? $"""<p class="status good">Connected as <b>{E(state.Username ?? "Microsoft account")}</b></p>"""
            : """<p class="status">Not connected. The MCP tools cannot work until you sign in.</p>""");
        if (state.PendingPrompt is { } prompt)
            html.Append($"""
                <div class="device"><p>Open <a href="{E(prompt.VerificationUrl)}" target="_blank" rel="noreferrer">{E(prompt.VerificationUrl)}</a>,
                enter the code below and sign in with the personal Microsoft account that owns the OneDrive.
                This page refreshes itself.</p><code class="code">{E(prompt.UserCode)}</code></div>
                """);
        if (state.Error is not null) html.Append($"""<p class="error">Sign-in failed: {E(state.Error)}</p>""");
        html.Append("""<div class="actions"><form method="post" action="connect"><button>""")
            .Append(state.Connected ? "Renew sign-in" : "Connect Microsoft account").Append("</button></form>");
        if (state.Connected)
            html.Append("""<form method="post" action="disconnect"><button class="secondary">Disconnect</button></form>""");
        html.Append("</div></section>");

        html.Append("<section><h2>Root folder</h2>");
        var root = roots.Get();
        if (root is null)
        {
            html.Append("<p class=\"status\">No root folder selected. The MCP tools refuse every request until you choose one.</p>");
        }
        else if (state.Connected)
        {
            try
            {
                var item = await graph.TryGetItemAsync(GraphClient.ItemUrl(root.DriveId, root.ItemId), cancellationToken);
                html.Append(item is null
                    ? "<p class=\"error\">The selected folder no longer exists. Choose a new one.</p>"
                    : $"""<p class="status good">Agents can read and write inside <b>{E(item.DisplayPath())}</b> and all its subfolders.</p>""");
            }
            catch (DriveException exception) { html.Append($"""<p class="error">{E(exception.Message)}</p>"""); }
        }
        else
        {
            html.Append($"""<p class="status">Folder ID <code>{E(root.ItemId)}</code> (connect the account to see its name).</p>""");
        }
        html.Append("<div class=\"actions\">");
        if (state.Connected) html.Append("""<a class="button" href="browse">Choose folder…</a>""");
        if (root is not null) html.Append("""<form method="post" action="root/clear"><button class="secondary">Clear</button></form>""");
        html.Append("</div></section>");

        if (root is not null && state.Connected)
        {
            html.Append("<section><h2>What agents see in the root</h2>");
            try
            {
                var listing = await drive.ListAsync("", cancellationToken);
                if (listing.Items.Count == 0) html.Append("<p>The folder is empty.</p>");
                else
                {
                    html.Append("<table><tr><th>Name</th><th>Type</th><th>Size</th><th>Modified (UTC)</th></tr>");
                    foreach (var entry in listing.Items.Take(PreviewItems))
                        html.Append($"""<tr><td>{(entry.Type == "folder" ? "📁 " : "")}{E(entry.Name)}</td><td>{E(entry.Type)}</td><td>{(entry.Type == "file" ? $"{entry.Size:N0}&nbsp;B" : "")}</td><td>{entry.LastModified?.UtcDateTime:yyyy-MM-dd HH:mm}</td></tr>""");
                    html.Append("</table>");
                    if (listing.Items.Count > PreviewItems) html.Append($"<p class=\"hint\">…and {listing.Items.Count - PreviewItems} more.</p>");
                }
            }
            catch (DriveException exception) { html.Append($"""<p class="error">{E(exception.Message)}</p>"""); }
            html.Append("</section>");
        }

        html.Append("""
            <section><h2>MCP endpoint</h2><p><code>/mcp</code> (Streamable HTTP, header <code>X-Api-Key</code>). Tools:
            <code>onedrive_list_folder</code>, <code>onedrive_search</code>, <code>onedrive_get_item</code>, <code>onedrive_read_file</code>,
            <code>onedrive_write_file</code>, <code>onedrive_create_folder</code>, <code>onedrive_move_item</code>. There is no delete tool.</p></section>
            """);

        return Page("OneDrive MCP", html.ToString(), error, refresh: state.PendingPrompt is not null);
    }

    private static async Task<IResult> BrowseAsync(string? id, IGraphTokenSource tokens, GraphClient graph, CancellationToken cancellationToken)
    {
        if (!(await tokens.GetStateAsync()).Connected) return Results.Redirect("./");
        var html = new StringBuilder();
        try
        {
            var folder = await graph.GetItemAsync(GraphClient.MyItemUrl(id), cancellationToken);
            var (children, truncated) = await graph.GetCollectionAsync(
                GraphClient.Page(GraphClient.MyItemUrl(folder.Id) + "/children"), 1000, cancellationToken);

            html.Append($"""<section><h2>{E(folder.DisplayPath())}</h2><div class="actions">""");
            if (folder.ParentId is not null)
                html.Append($"""<a class="button secondary" href="browse?id={Uri.EscapeDataString(folder.ParentId)}">⬆ Up</a>""");
            html.Append($"""
                <form method="post" action="root"><input type="hidden" name="id" value="{E(folder.Id)}">
                <button>Use this folder as root</button></form><a class="button quiet" href="./">Cancel</a></div>
                """);
            if (folder.ParentId is null)
                html.Append("<p class=\"hint\">This is the top of your OneDrive. Choosing it gives agents access to everything.</p>");

            var subfolders = children.Where(child => child.IsFolder && !child.IsRemote)
                .OrderBy(child => child.Name, StringComparer.CurrentCultureIgnoreCase).ToList();
            if (subfolders.Count == 0) html.Append("<p>No subfolders.</p>");
            else
            {
                html.Append("<ul class=\"folders\">");
                foreach (var child in subfolders)
                    html.Append($"""<li><a href="browse?id={Uri.EscapeDataString(child.Id)}">📁 {E(child.Name)}</a> <span class="hint">{child.ChildCount} items</span></li>""");
                html.Append("</ul>");
            }
            if (truncated) html.Append("<p class=\"hint\">Only the first 1000 items are shown.</p>");
            html.Append("</section>");
        }
        catch (DriveException exception)
        {
            return Page("Choose root folder", "<p><a href=\"./\">Back</a></p>", exception.Message, statusCode: exception.StatusCode is >= 400 and < 600 ? exception.StatusCode : 502);
        }
        return Page("Choose root folder", html.ToString(), null);
    }

    private static string E(string? value) => WebUtility.HtmlEncode(value ?? "");

    private static IResult Page(string title, string body, string? error, bool refresh = false, int statusCode = 200) =>
        Results.Content($$"""
            <!doctype html>
            <html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
            {{(refresh ? "<meta http-equiv=\"refresh\" content=\"5\">" : "")}}
            <title>{{E(title)}}</title>
            <style>
              :root { color-scheme: light dark; --bg: #f6f7f9; --card: #fff; --line: #dde1e6; --text: #1f2328; --muted: #656d76; --accent: #0f6cbd; --good: #e6f4ea; --bad: #fdecea; --note: #f1f3f5; }
              @media (prefers-color-scheme: dark) { :root { --bg: #16181c; --card: #1f2227; --line: #343840; --text: #e6e8eb; --muted: #9aa1a9; --accent: #4ea1f3; --good: #1f3a28; --bad: #4a2323; --note: #2a2e34; } }
              * { box-sizing: border-box; }
              body { margin: 0; font: 15px/1.5 system-ui, -apple-system, "Segoe UI", sans-serif; background: var(--bg); color: var(--text); }
              main { max-width: 900px; margin: 0 auto; padding: 24px 16px 48px; }
              h1 { font-size: 24px; margin: 0 0 16px; } h2 { font-size: 17px; margin: 0 0 10px; word-break: break-word; }
              section { background: var(--card); border: 1px solid var(--line); border-radius: 10px; padding: 18px; margin-bottom: 16px; }
              .status { background: var(--note); padding: 10px 12px; border-radius: 8px; } .status.good { background: var(--good); }
              .error { background: var(--bad); padding: 10px 12px; border-radius: 8px; }
              .hint { color: var(--muted); font-size: 13px; }
              .actions { display: flex; gap: 8px; flex-wrap: wrap; align-items: center; margin-top: 12px; } form { margin: 0; }
              button, .button { display: inline-block; border: 0; border-radius: 8px; padding: 8px 14px; background: var(--accent); color: #fff; font: inherit; font-weight: 600; cursor: pointer; text-decoration: none; }
              .secondary { background: var(--note); color: var(--text); } .quiet { background: transparent; color: var(--muted); }
              .device { border: 1px dashed var(--line); border-radius: 8px; padding: 12px; margin: 12px 0; }
              .code { display: inline-block; font-size: 22px; letter-spacing: .15em; padding: 6px 12px; border-radius: 6px; background: var(--note); }
              table { border-collapse: collapse; width: 100%; } th, td { text-align: left; padding: 6px; border-bottom: 1px solid var(--line); }
              .folders { list-style: none; padding: 0; margin: 12px 0 0; } .folders li { padding: 6px 0; border-bottom: 1px solid var(--line); }
              a { color: var(--accent); } code { font-size: 13px; word-break: break-all; }
            </style></head><body><main>
            <h1>{{E(title)}}</h1>
            {{(error is null ? "" : $"<p class=\"error\">{E(error)}</p>")}}
            {{body}}
            </main></body></html>
            """, "text/html; charset=utf-8", Encoding.UTF8, statusCode);
}
