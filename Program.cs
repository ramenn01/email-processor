

using Azure.Identity;
using Microsoft.Graph;
using Microsoft.Graph.Me.MailFolders.Item.ChildFolders.Item.Messages.Item.Move;
using Microsoft.Identity.Client;
using Microsoft.Kiota.Abstractions;
using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

namespace EmailProcessor
{
    internal class Program
    {
        static async Task Main(string[] args)
        {
            var clientId = "d835d41e-e5ca-46b3-baf9-6976997a2513";
            var tenantId = "6bd42e0d-305c-49ae-b9ac-6df48201b7d4";

            // Create the credential
            var credential = new InteractiveBrowserCredential(new InteractiveBrowserCredentialOptions
            {
                TenantId = tenantId,
                ClientId = clientId,
                RedirectUri = new Uri("http://localhost")
            });

            // Define the permission scopes you need
            string[] scopes = ["https://graph.microsoft.com/.default"];

            // Create the GraphServiceClient instance
            var graphClient = new GraphServiceClient(credential, scopes);


            Console.WriteLine("Getting emails from inbox...");

            var folders = await graphClient.Me.MailFolders.GetAsync();
            var targetFolder = folders!.Value!.FirstOrDefault(f => string.Equals(f.DisplayName, "Extract", StringComparison.OrdinalIgnoreCase));
            var destinationFolder = folders!.Value!.FirstOrDefault(f => string.Equals(f.DisplayName, "Done", StringComparison.OrdinalIgnoreCase));
            if (targetFolder == null)
            {
                Console.WriteLine("Folder not found!");
                return;
            }


            Microsoft.Graph.Models.MessageCollectionResponse? messages = await graphClient.Me.MailFolders[targetFolder.Id].Messages
                .GetAsync(requestConfig => {
                requestConfig.QueryParameters.Top = 350;
                requestConfig.QueryParameters.Select = new[] { "id", "subject", "bodyPreview", "body" };
            });

            string filePath = "emails.csv";

            using (StreamWriter writer = new StreamWriter(filePath, append: true))
            {
                if (messages != null && messages.Value != null)
                {
                    foreach (Microsoft.Graph.Models.Message message in messages.Value)
                    {
                        if(message == null)
                        {
                            continue;
                        }

                        string subject = Sanitize(message.Subject != null ? message.Subject : "");
                        string body = Sanitize(message.Body != null && message.Body.Content != null ? message.Body.Content : "");

                        // Write to CSV line
                        await writer.WriteLineAsync($"{subject},{body}");

                        Microsoft.Graph.Me.Messages.Item.Move.MovePostRequestBody moveRequest = new()
                        {
                            DestinationId = destinationFolder.Id
                        };

                        //public async Task<global::Microsoft.Graph.Models.Message?> PostAsync(global::Microsoft.Graph.Me.Messages.Item.Move.MovePostRequestBody body, 
                            
                        var movedMessage = await graphClient.Me.Messages[message.Id].Move.PostAsync(moveRequest);

                        Console.WriteLine($"Processed: {subject}");
                    }
                }
            }

            Console.WriteLine("All emails processed.");
        }

        static string Sanitize(string input)
        {
            if (string.IsNullOrWhiteSpace(input))
                return "";

            return input.Replace(",", " ").Replace("\r", " ").Replace("\n", " ").Trim();
        }
    }
}
