if (args.Contains("--healthcheck"))
{
    // Used by the Docker HEALTHCHECK, because the aspnet base image has no curl.
    using var client = new HttpClient { Timeout = TimeSpan.FromSeconds(3) };
    try { return (await client.GetAsync("http://127.0.0.1:8080/health")).IsSuccessStatusCode ? 0 : 1; }
    catch (Exception) { return 1; }
}

await OneDriveMcp.App.Create(args).RunAsync();
return 0;
