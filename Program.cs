using Azure.Identity;
using Microsoft.Graph;
using Microsoft.Extensions.Configuration;

var configuration = new ConfigurationBuilder()
    .SetBasePath(AppContext.BaseDirectory)
    .AddJsonFile("appsettings.json", optional: false, reloadOnChange: false)
    .Build();

var clientId = configuration["Graph:ClientId"]
    ?? throw new InvalidOperationException("Graph:ClientId missing from appsettings.json");
var tenantId = configuration["Graph:TenantId"] ?? "consumers";
var scopes = configuration.GetSection("Graph:Scopes").Get<string[]>()
    ?? new[] { "User.Read" };

if (clientId.StartsWith("PASTE_", StringComparison.OrdinalIgnoreCase)
    || clientId.StartsWith("REPLACE_", StringComparison.OrdinalIgnoreCase))
{
    Console.WriteLine("ERROR: Set your real Client ID in appsettings.json before running.");
    return;
}

var credentialOptions = new DeviceCodeCredentialOptions
{
    ClientId = clientId,
    TenantId = tenantId,
    DeviceCodeCallback = (code, cancellation) =>
    {
        Console.WriteLine(code.Message);
        return Task.CompletedTask;
    }
};

var credential = new DeviceCodeCredential(credentialOptions);
var graphClient = new GraphServiceClient(credential, scopes);

Console.WriteLine("Signing in...\n");

var me = await graphClient.Me.GetAsync();

Console.WriteLine($"\nSuccess! You are signed in as: {me?.DisplayName}");
Console.WriteLine($"Email: {me?.UserPrincipalName}");