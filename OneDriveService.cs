using Microsoft.Graph;
using Microsoft.Graph.Models;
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

        /// <summary>
        /// Almost every OneDrive call needs the drive's own ID first, not just
        /// the signed-in user's ID. We fetch it once and cache it.
        /// </summary>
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

        /// <summary>
        /// Creates a folder under the root. Throws if a folder or file with that
        /// name already exists (conflictBehavior = "fail"), so we get an honest
        /// error instead of silently creating "MyFolder 1".
        /// </summary>
        public async Task<DriveItem> CreateFolderAsync(string name)
        {
            var driveId = await GetDriveIdAsync();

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
    }
}
