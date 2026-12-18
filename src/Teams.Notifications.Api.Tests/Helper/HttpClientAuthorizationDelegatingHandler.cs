using System.Text;
using System.Text.Json;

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
        if (!response.IsSuccessStatusCode) await ExposeErrorBodyAsync(request, response, cancellationToken);
        return response;
    }

    // The API returns plain-text error messages, which the generated client can't deserialize (it hides the body).
    // Re-wrap non-JSON error bodies as JSON strings so ApiException.Response contains the real message.
    private static async Task ExposeErrorBodyAsync(HttpRequestMessage request, HttpResponseMessage response, CancellationToken cancellationToken)
    {
        var body = await response.Content.ReadAsStringAsync(cancellationToken);
        Console.WriteLine($"HTTP {(int)response.StatusCode} {response.ReasonPhrase} for {request.Method} {request.RequestUri}{Environment.NewLine}Response body: {(string.IsNullOrWhiteSpace(body) ? "<empty>" : body)}");

        if (string.IsNullOrWhiteSpace(body) || response.Content.Headers.ContentType?.MediaType?.Contains("json", StringComparison.OrdinalIgnoreCase) == true) return;

        response.Content = new StringContent(JsonSerializer.Serialize(body), Encoding.UTF8, "application/json");
    }
}