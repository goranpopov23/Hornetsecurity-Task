using Azure.Identity;
using Microsoft.Extensions.Configuration;
using Microsoft.Graph;
using OneDriveApp;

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

//Logging in
var me = await graphClient.Me.GetAsync();

Console.WriteLine($"\nSuccess! You are signed in as: {me?.DisplayName}");
Console.WriteLine($"Email: {me?.UserPrincipalName}");

//Creating a folder
var oneDrive = new OneDriveService(graphClient);

Console.WriteLine("\nCreating a test folder 'Test' in your OneDrive root...");
var folder = await oneDrive.CreateFolderAsync("Test");
Console.WriteLine($"Created folder '{folder.Name}' (id: {folder.Id})");

//Upload a file
var sampleFilePath = Path.Combine(Path.GetTempPath(), "onedrive-sample.txt");
File.WriteAllText(sampleFilePath, $"Hello from OneDriveApp! Generated at {DateTimeOffset.UtcNow:O}");

Console.WriteLine($"\nUploading '{sampleFilePath}' to Test213...");
var uploaded = await oneDrive.UploadFileAsync(sampleFilePath, "Test213");
Console.WriteLine($"Uploaded '{uploaded.Name}' ({uploaded.Size} bytes, id: {uploaded.Id})");

//Download a file
var downloadPath = Path.Combine(Path.GetTempPath(), $"onedrive-download-{Guid.NewGuid():N}.txt");

Console.WriteLine($"\nDownloading '{uploaded.Name}' back to {downloadPath}...");
await oneDrive.DownloadFileAsync(uploaded.Id!, downloadPath);
Console.WriteLine("Download complete.");