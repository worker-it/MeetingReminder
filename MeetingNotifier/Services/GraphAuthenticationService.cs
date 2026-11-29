using Microsoft.Extensions.Logging;
using Microsoft.Identity.Client;
using Microsoft.Identity.Client.Extensions.Msal;

namespace MeetingNotifier.Services;

public sealed class GraphAuthenticationService
{
    private static readonly string[] Scopes = ["User.Read", "Calendars.Read"];
    private readonly ConfigurationService configuration;
    private readonly ILogger<GraphAuthenticationService> logger;
    private IPublicClientApplication? application;
    private string? applicationClientId;
    private string? applicationTenantId;
    private MsalCacheHelper? cacheHelper;

    public GraphAuthenticationService(ConfigurationService configuration, ILogger<GraphAuthenticationService> logger)
    {
        this.configuration = configuration;
        this.logger = logger;
    }

    public bool IsConfigured => Guid.TryParse(configuration.Configuration.ClientId, out _) &&
        !string.IsNullOrWhiteSpace(configuration.Configuration.TenantId);

    private async Task<IPublicClientApplication> GetApplicationAsync()
    {
        if (!IsConfigured) throw new InvalidOperationException("Set ClientId and TenantId in config.json.");
        string clientId = configuration.Configuration.ClientId;
        string tenantId = configuration.Configuration.TenantId;
        if (application is not null && applicationClientId == clientId && applicationTenantId == tenantId) return application;
        var app = PublicClientApplicationBuilder.Create(clientId)
            .WithAuthority(AzureCloudInstance.AzurePublic, tenantId)
            .WithDefaultRedirectUri()
            .Build();
        var storage = new StorageCreationPropertiesBuilder("msal.cache", configuration.DirectoryPath).Build();
        var helper = await MsalCacheHelper.CreateAsync(storage);
        helper.RegisterCache(app.UserTokenCache);
        cacheHelper = helper;
        application = app;
        applicationClientId = clientId;
        applicationTenantId = tenantId;
        return app;
    }

    public async Task<string> GetTokenAsync(bool interactive, CancellationToken cancellationToken = default)
    {
        var app = await GetApplicationAsync();
        var account = (await app.GetAccountsAsync()).FirstOrDefault();
        if (account is not null)
        {
            try
            {
                var cached = await app.AcquireTokenSilent(Scopes, account).ExecuteAsync(cancellationToken);
                return cached.AccessToken;
            }
            catch (MsalUiRequiredException) { logger.LogInformation("Interactive sign-in is required."); }
        }
        if (!interactive) throw new MsalUiRequiredException("sign_in_required", "Sign in to Microsoft 365.");
        var token = await app.AcquireTokenInteractive(Scopes).ExecuteAsync(cancellationToken);
        logger.LogInformation("Microsoft 365 sign-in succeeded.");
        return token.AccessToken;
    }
}
