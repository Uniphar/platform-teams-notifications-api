namespace Teams.Notifications.Api.Tests.Helper;

internal sealed class HttpClientAuthorizationDelegatingHandler : DelegatingHandler
{
    private readonly TokenCredential _credential;
    private readonly string _scope;

    public HttpClientAuthorizationDelegatingHandler(TokenCredential credential, IConfiguration configuration)
    {
        _credential = credential;
        var apiClientId = configuration["platform-teams-notification-api-client-id"] ?? throw new InvalidOperationException("platform-teams-notification-api-client-id is required");
        _scope = $"api://platform-teams-notification-api/{apiClientId}/.default";
    }

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        var token = await _credential.GetTokenAsync(new([_scope]), cancellationToken);
        request.Headers.Authorization = new("Bearer", token.Token);
        var response = await base.SendAsync(request, cancellationToken);
        if (!response.IsSuccessStatusCode) await LogFailureAsync(request, response, cancellationToken);
        return response;
    }

    // The generated client hides the body when it can't deserialize an error response, so log it here.
    private static async Task LogFailureAsync(HttpRequestMessage request, HttpResponseMessage response, CancellationToken cancellationToken)
    {
        await response.Content.LoadIntoBufferAsync(cancellationToken);
        var body = await response.Content.ReadAsStringAsync(cancellationToken);
        Console.WriteLine($"HTTP {(int)response.StatusCode} {response.ReasonPhrase} for {request.Method} {request.RequestUri}{Environment.NewLine}Response body: {(string.IsNullOrWhiteSpace(body) ? "<empty>" : body)}");
    }
}