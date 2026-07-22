using Microsoft.Graph;
using Microsoft.Graph.Models;
using Microsoft.Graph.Models.ODataErrors;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OneDriveApp
{
    public class OneDriveService
    {
        private readonly GraphServiceClient _client;
        private string? _driveId;

        public OneDriveService(GraphServiceClient client) => _client = client;
        public async Task<string> GetDriveIdAsync()
        {
            if (_driveId is not null)
            {
                return _driveId;
            }

            var drive = await _client.Me.Drive.GetAsync();
            _driveId = drive?.Id
                ?? throw new InvalidOperationException("Could not resolve drive id.");
            return _driveId;
        }
        public async Task<DriveItem> CreateFolderAsync(string name)
        {
            var driveId = await GetDriveIdAsync();

            try
            {
                var existing = await _client.Drives[driveId].Items[$"root:/{name}:"].GetAsync();
                if (existing?.Folder is not null)
                {
                    return existing;
                }
            }
            catch (ODataError error) when (error.ResponseStatusCode == 404)
            {
                
            }

            var body = new DriveItem
            {
                Name = name,
                Folder = new Folder(),
                AdditionalData = new Dictionary<string, object>
                {
                    ["@microsoft.graph.conflictBehavior"] = "fail",
                },
            };

            return await _client.Drives[driveId].Items["root"].Children.PostAsync(body)
                ?? throw new InvalidOperationException("Folder creation returned no item.");
        }

        public async Task<DriveItem> UploadFileAsync(string localPath, string remoteFolder, string? remoteName = null)
        {
            if (!File.Exists(localPath))
            {
                throw new FileNotFoundException("Local file not found.", localPath);
            }

            var driveId = await GetDriveIdAsync();
            remoteName ??= Path.GetFileName(localPath);

            var itemPath = $"root:/{remoteFolder}/{remoteName}:";

            await using var stream = File.OpenRead(localPath);

            return await _client.Drives[driveId].Items[itemPath].Content.PutAsync(stream)
                ?? throw new InvalidOperationException("Upload returned no item.");
        }

        public async Task DownloadFileAsync(string itemId, string localPath)
        {
            var driveId = await GetDriveIdAsync();

            await using var remote = await _client.Drives[driveId].Items[itemId].Content.GetAsync()
                ?? throw new InvalidOperationException("The item has no downloadable content.");

            await using var local = File.Create(localPath);
            await remote.CopyToAsync(local);
        }
    }
}
