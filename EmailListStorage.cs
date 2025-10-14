using System;
using System.Collections.Generic;
using System.IO;
using Newtonsoft.Json;

namespace MailGuardVSTO
{
    public static class EmailListStorage
    {
        private static readonly string BaseFolder =
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "EmailListStorage");
        private static readonly string BaseFolderList =
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Email-List");

        // ⚠️ Không dùng readonly để cho phép fallback
        public static string EmailListFile = @"\\192.168.0.101\Email-List\email_lists.json";
        public static string ProposalFile = @"\\192.168.0.101\EmailListStorage\proposals.json";

        static EmailListStorage()
        {
            try
            {
                // Fallback nếu UNC không truy cập được
                if (!CanAccessNetworkPath(Path.GetDirectoryName(EmailListFile)))
                {
                    EmailListFile = Path.Combine(BaseFolderList, "email_lists.json");
                }

                if (!CanAccessNetworkPath(Path.GetDirectoryName(ProposalFile)))
                {
                    ProposalFile = Path.Combine(BaseFolder, "proposals.json");
                }

                Directory.CreateDirectory(Path.GetDirectoryName(EmailListFile));
                Directory.CreateDirectory(Path.GetDirectoryName(ProposalFile));

                if (!File.Exists(EmailListFile))
                    SaveLists(new EmailLists { whitelist = new List<EmailListItem>(), blacklist = new List<EmailListItem>() });

                if (!File.Exists(ProposalFile))
                    SaveProposals(new List<EmailListItem>());
            }
            catch (Exception ex)
            {
                Console.WriteLine("EmailListStorage init error: " + ex.Message);
            }
        }

        private static bool CanAccessNetworkPath(string path)
        {
            try
            {
                return !string.IsNullOrEmpty(path) && Directory.Exists(path);
            }
            catch
            {
                return false;
            }
        }

        public static EmailLists LoadLists()
        {
            try
            {
                string json = File.ReadAllText(EmailListFile);
                return JsonConvert.DeserializeObject<EmailLists>(json)
                       ?? new EmailLists { whitelist = new List<EmailListItem>(), blacklist = new List<EmailListItem>() };
            }
            catch
            {
                return new EmailLists { whitelist = new List<EmailListItem>(), blacklist = new List<EmailListItem>() };
            }
        }

        public static void SaveLists(EmailLists lists)
        {
            try
            {
                var json = JsonConvert.SerializeObject(lists, Formatting.Indented);
                File.WriteAllText(EmailListFile, json);
            }
            catch (Exception ex)
            {
                Console.WriteLine("SaveLists error: " + ex.Message);
            }
        }

        public static void SaveProposals(List<EmailListItem> proposals)
        {
            try
            {
                var json = JsonConvert.SerializeObject(proposals, Formatting.Indented);
                File.WriteAllText(ProposalFile, json);
            }
            catch (Exception ex)
            {
                Console.WriteLine("SaveProposals error: " + ex.Message);
            }
        }

        public static List<EmailListItem> LoadProposals()
        {
            try
            {
                string json = File.ReadAllText(ProposalFile);
                return JsonConvert.DeserializeObject<List<EmailListItem>>(json) ?? new List<EmailListItem>();
            }
            catch
            {
                return new List<EmailListItem>();
            }
        }
    }
}
