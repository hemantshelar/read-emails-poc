using Microsoft.Graph;
using Microsoft.Identity.Client;
using Microsoft.Kiota.Abstractions.Authentication;
using ReadEmailsPoc.Configuration;

namespace ReadEmailsPoc.Auth;

public sealed class GraphAuthProvider
{
    private static readonly string[] Scopes =
    [
        "Mail.Read",
        "Calendars.Read",
        "User.Read"
    ];

    private readonly IPublicClientApplication _msalApp;

    public GraphAuthProvider(AzureAdOptions options)
    {
        if (string.IsNullOrWhiteSpace(options.TenantId) || options.TenantId == "YOUR_TENANT_ID")
        {
            throw new InvalidOperationException(
                "AzureAd:TenantId is not configured. Set it in appsettings.json or user secrets.");
        }

        if (string.IsNullOrWhiteSpace(options.ClientId) || options.ClientId == "YOUR_CLIENT_ID")
        {
            throw new InvalidOperationException(
                "AzureAd:ClientId is not configured. Set it in appsettings.json or user secrets.");
        }

        _msalApp = PublicClientApplicationBuilder
            .Create(options.ClientId)
            .WithAuthority(AzureCloudInstance.AzurePublic, options.TenantId)
            .WithRedirectUri("http://localhost")
            .Build();
    }

    public async Task<GraphServiceClient> CreateAuthenticatedClientAsync(CancellationToken cancellationToken = default)
    {
        var account = (await _msalApp.GetAccountsAsync()).FirstOrDefault();

        AuthenticationResult result;
        try
        {
            result = await _msalApp.AcquireTokenSilent(Scopes, account)
                .ExecuteAsync(cancellationToken);
        }
        catch (MsalUiRequiredException)
        {
            result = await _msalApp.AcquireTokenWithDeviceCode(Scopes, callback =>
            {
                Console.WriteLine(callback.Message);
                return Task.CompletedTask;
            }).ExecuteAsync(cancellationToken);
        }

        var authProvider = new BaseBearerTokenAuthenticationProvider(
            new StaticAccessTokenProvider(result.AccessToken));

        return new GraphServiceClient(authProvider);
    }

    private sealed class StaticAccessTokenProvider(string accessToken) : IAccessTokenProvider
    {
        public AllowedHostsValidator AllowedHostsValidator { get; } = new();

        public Task<string> GetAuthorizationTokenAsync(
            Uri uri,
            Dictionary<string, object>? additionalAuthenticationContext = null,
            CancellationToken cancellationToken = default) =>
            Task.FromResult(accessToken);
    }
}
