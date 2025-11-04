

using Azure.Identity;
using Microsoft.Graph;
using Microsoft.Graph.Models;
using System.Text.RegularExpressions;

namespace EmailProcessor
{
    internal class Program
    {
        static async Task Main()
        {
            bool bProcessEmail = false;
            bool bCheckEmail = true;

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
            GraphServiceClient graphClient = new(credential, scopes);

            Console.WriteLine("Getting emails from inbox...");

            var folders = await graphClient.Me.MailFolders.GetAsync();
            MailFolder? targetFolder = folders!.Value!.FirstOrDefault(f => string.Equals(f.DisplayName, "Extract2", StringComparison.OrdinalIgnoreCase));
            MailFolder? destinationFolder = folders!.Value!.FirstOrDefault(f => string.Equals(f.DisplayName, "Done", StringComparison.OrdinalIgnoreCase));
            MailFolder? destinationFolder2 = folders!.Value!.FirstOrDefault(f => string.Equals(f.DisplayName, "Extract5", StringComparison.OrdinalIgnoreCase));
            if (targetFolder == null || destinationFolder == null || destinationFolder2 == null)
            {
                Console.WriteLine("Folder not found!");
                return;
            }

            if (bProcessEmail)
            {
                MessageCollectionResponse? messages = await graphClient.Me.MailFolders[targetFolder.Id].Messages
                .GetAsync(requestConfig =>
                {
                    requestConfig.QueryParameters.Top = 350;
                    requestConfig.QueryParameters.Select = ["id", "subject", "body"];
                });

                string filePath = "emails.csv";

                using (StreamWriter writer = new(filePath, append: true))
                {
                    if (messages != null && messages.Value != null)
                    {
                        for (int i = 0; i < messages.Value.Count; i++)
                        {
                            Microsoft.Graph.Models.Message message = messages.Value[i];
                            if (message == null)
                            {
                                continue;
                            }

                            string subject = Sanitize(message.Subject ?? "");
                            string body = Sanitize(message.Body != null && message.Body.Content != null ? message.Body.Content : "");

                            // Write to CSV line
                            await writer.WriteLineAsync($"{subject},{body}");

                            Microsoft.Graph.Me.Messages.Item.Move.MovePostRequestBody moveRequest = new()
                            {
                                DestinationId = destinationFolder.Id
                            };

                            var movedMessage = await graphClient.Me.Messages[message.Id].Move.PostAsync(moveRequest);

                            Console.WriteLine($"Processed: {subject}");
                        }
                    }
                }

                Console.WriteLine("All emails processed.");
            }

            if (bCheckEmail)
            {
                MessageCollectionResponse? messages = await graphClient.Me.MailFolders[targetFolder.Id].Messages
                .GetAsync(requestConfig =>
                {
                    requestConfig.QueryParameters.Top = 350;
                    requestConfig.QueryParameters.Select = ["id", "subject", "body"];
                });

                
                while(messages != null && messages.Value != null && messages.Value.Count > 0)
                {
                    await CheckEmailAsync(graphClient, destinationFolder, destinationFolder2, messages);

                    messages = await graphClient.Me.MailFolders[targetFolder.Id].Messages
                    .GetAsync(requestConfig =>
                    {
                        requestConfig.QueryParameters.Top = 350;
                        requestConfig.QueryParameters.Select = ["id", "subject", "body"];
                    });
                }
            }
        }

        static async Task CheckEmailAsync(GraphServiceClient graphClient, MailFolder destinationFolder, MailFolder destinationFolder2, MessageCollectionResponse? messages)
        {
            // Words to search for
            string[] searchTerms =
            [
                /*"recruiter",
                "resume",
                "onsite",
                "job description",
                "software engineer",
                "interview",
                "engineer"*/
                "wsj"
            ];

            string filePathLog = @"C:\Users\RobertAmenn\Desktop\logs.txt";
            using StreamWriter writer = new(filePathLog, false); // false = overwrite

            List<Message> moveMessageList = [];
            List<Message> moveRecruiterMessageList = [];

            if (messages != null && messages.Value != null)
            {
                for (int i = 0; i < messages.Value.Count; i++)
                {
                    Message message = messages.Value[i];
                    if (message == null)
                    {
                        continue;
                    }

                    string subject = message.Subject ?? "";
                    string body = message.Body != null && message.Body.Content != null ? message.Body.Content : "";

                    await writer.WriteLineAsync($"Processing {subject}");
                    bool match = false;
                    foreach (var term in searchTerms)
                    {
                        // Use regex to find the word (case-insensitive)
                        var regex = new Regex(@"\b" + Regex.Escape(term) + @"\b", RegexOptions.IgnoreCase);
                        var matches = regex.Matches(body);

                        if (matches.Count > 0)
                        {
                            match = true;
                            moveRecruiterMessageList.Add(message);
                            break;
                        }
                    }

                    if(match == false)
                    {
                        moveMessageList.Add(message);
                    }
                }

                foreach (Message message in moveRecruiterMessageList)
                {
                    if (message == null) { continue; }

                    await writer.WriteLineAsync($"Moving to Recruiter folder with id of {message.Id}.");
                    Microsoft.Graph.Me.Messages.Item.Move.MovePostRequestBody moveRequest = new()
                    {
                        DestinationId = destinationFolder.Id
                    };

                    await graphClient.Me.Messages[message.Id].Move.PostAsync(moveRequest);
                }


                foreach (Message message in moveMessageList)
                {
                    if(message == null) { continue; }

                    await writer.WriteLineAsync($"Not Found moving to proper folder with id of {message.Id}.");
                    Microsoft.Graph.Me.Messages.Item.Move.MovePostRequestBody moveRequest = new()
                    {
                        DestinationId = destinationFolder2.Id
                    };

                    await graphClient.Me.Messages[message.Id].Move.PostAsync(moveRequest);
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
