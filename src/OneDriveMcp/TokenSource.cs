using Microsoft.Identity.Client;

namespace OneDriveMcp;

public sealed record DeviceCodePrompt(string UserCode, string VerificationUrl, DateTimeOffset ExpiresAt);

public sealed record ConnectionState(bool Connected, string? Username, DeviceCodePrompt? PendingPrompt, string? Error);

/// <summary>Supplies delegated Microsoft Graph access tokens for the connected personal account.</summary>
public interface IGraphTokenSource
{
    Task<string> GetAccessTokenAsync(CancellationToken cancellationToken);
    Task<ConnectionState> GetStateAsync();
    Task StartSignInAsync(CancellationToken cancellationToken);
    Task DisconnectAsync();
}

/// <summary>
/// MSAL public client with device-code sign-in. The token cache (refresh token) is stored in the data directory,
/// so treat that volume as a secret.
/// </summary>
public sealed class MsalTokenSource : IGraphTokenSource
{
    private readonly OneDriveOptions _options;
    private const string MissingClientId =
        "ONEDRIVE_CLIENT_ID is not configured. Register an Entra app for personal Microsoft accounts (see the README) and set its client ID.";

    private readonly IPublicClientApplication? _client;
    private readonly string _cachePath;
    private readonly SemaphoreSlim _cacheLock = new(1, 1);
    private readonly Lock _stateLock = new();
    private Task? _signInTask;
    private DeviceCodePrompt? _pendingPrompt;
    private string? _lastError;

    public MsalTokenSource(OneDriveOptions options)
    {
        _options = options;
        Directory.CreateDirectory(options.DataDirectory);
        _cachePath = Path.Combine(Path.GetFullPath(options.DataDirectory), "token-cache.bin");
        if (string.IsNullOrWhiteSpace(options.ClientId)) return; // UI and tools report MissingClientId
        _client = PublicClientApplicationBuilder.Create(options.ClientId)
            .WithAuthority($"https://login.microsoftonline.com/{options.Tenant}")
            .Build();
        RegisterPersistentCache(_client.UserTokenCache);
    }

    public async Task<string> GetAccessTokenAsync(CancellationToken cancellationToken)
    {
        if (_client is null) throw new DriveException(MissingClientId, StatusCodes.Status503ServiceUnavailable);
        var account = (await _client.GetAccountsAsync()).FirstOrDefault()
            ?? throw new DriveException(
                "No Microsoft account is connected. An administrator must sign in in the OneDrive MCP web UI.",
                StatusCodes.Status503ServiceUnavailable);
        try
        {
            return (await _client.AcquireTokenSilent(_options.Scopes, account).ExecuteAsync(cancellationToken)).AccessToken;
        }
        catch (MsalUiRequiredException)
        {
            throw new DriveException(
                "The Microsoft sign-in has expired. An administrator must renew it in the OneDrive MCP web UI.",
                StatusCodes.Status503ServiceUnavailable);
        }
    }

    public async Task<ConnectionState> GetStateAsync()
    {
        if (_client is null) return new ConnectionState(false, null, null, MissingClientId);
        var account = (await _client.GetAccountsAsync()).FirstOrDefault();
        lock (_stateLock)
            return new ConnectionState(account is not null, account?.Username, _pendingPrompt, _lastError);
    }

    /// <summary>Starts device-code sign-in in the background and waits until the code to show is known.</summary>
    public async Task StartSignInAsync(CancellationToken cancellationToken)
    {
        if (_client is null) return;
        TaskCompletionSource promptReady;
        lock (_stateLock)
        {
            if (_signInTask is { IsCompleted: false }) return;
            _pendingPrompt = null;
            _lastError = null;
            promptReady = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            _signInTask = CompleteSignInAsync(promptReady);
        }

        try { await promptReady.Task.WaitAsync(TimeSpan.FromSeconds(15), cancellationToken); }
        catch (TimeoutException) { }
        catch (Exception exception) when (exception is not OperationCanceledException) { } // recorded in _lastError, shown on the page
    }

    private async Task CompleteSignInAsync(TaskCompletionSource promptReady)
    {
        try
        {
            await _client!.AcquireTokenWithDeviceCode(_options.Scopes, code =>
            {
                lock (_stateLock) _pendingPrompt = new DeviceCodePrompt(code.UserCode, code.VerificationUrl, code.ExpiresOn);
                promptReady.TrySetResult();
                return Task.CompletedTask;
            }).ExecuteAsync(CancellationToken.None);
            lock (_stateLock) _pendingPrompt = null;
        }
        catch (Exception exception)
        {
            lock (_stateLock)
            {
                _pendingPrompt = null;
                _lastError = exception.Message;
            }
            promptReady.TrySetException(exception);
        }
    }

    public async Task DisconnectAsync()
    {
        if (_client is not null)
            foreach (var account in await _client.GetAccountsAsync())
                await _client.RemoveAsync(account);
        await _cacheLock.WaitAsync();
        try { File.Delete(_cachePath); }
        finally { _cacheLock.Release(); }
        lock (_stateLock)
        {
            _pendingPrompt = null;
            _lastError = null;
        }
    }

    private void RegisterPersistentCache(ITokenCache cache)
    {
        cache.SetBeforeAccessAsync(async args =>
        {
            await _cacheLock.WaitAsync();
            try
            {
                if (File.Exists(_cachePath))
                    args.TokenCache.DeserializeMsalV3(await File.ReadAllBytesAsync(_cachePath), shouldClearExistingCache: true);
            }
            finally { _cacheLock.Release(); }
        });
        cache.SetAfterAccessAsync(async args =>
        {
            if (!args.HasStateChanged) return;
            await _cacheLock.WaitAsync();
            try
            {
                await File.WriteAllBytesAsync(_cachePath + ".tmp", args.TokenCache.SerializeMsalV3());
                File.Move(_cachePath + ".tmp", _cachePath, overwrite: true);
            }
            finally { _cacheLock.Release(); }
        });
    }
}
