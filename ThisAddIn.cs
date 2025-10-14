using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using Outlook = Microsoft.Office.Interop.Outlook;
using Newtonsoft.Json;
using System.IO;

namespace MailGuardVSTO
{
    public partial class ThisAddIn
    {
        private Outlook.Explorer currentExplorer;
        private Office.CommandBarButton infoButton;
        private Office.CommandBarButton showLinksButton;
        private Office.CommandBarButton contributeButton;
        private string lastCheckedEntryID = null;
        private bool showHiddenLinks = false;
        private readonly EmailChecker emailChecker = new EmailChecker();

        private readonly Dictionary<string, string> OriginalHtmlCache = new Dictionary<string, string>();
        private System.Windows.Forms.Timer selectionTimer;
        private string pendingEntryID = null;
        private readonly object comLock = new object();
        private bool isRestoring = false;

        private const string MailGuardOriginalHtmlProp = "MailGuardOriginalHtml";
        private const string MailGuardModifiedFlagProp = "MailGuardModified";

        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            try
            {
                currentExplorer = this.Application.ActiveExplorer();
                if (currentExplorer != null)
                    currentExplorer.SelectionChange += Explorer_SelectionChange;

                selectionTimer = new System.Windows.Forms.Timer();
                selectionTimer.Interval = 600;
                selectionTimer.Tick += SelectionTimer_Tick;

                RestoreAllModifiedEmails();
                AddToolbarButtons();

                Debug.WriteLine("MailGuard started successfully.");
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Startup error: " + ex.ToString());
            }
        }

        private void AddToolbarButtons()
        {
            try
            {
                Office.CommandBars commandBars = this.Application.ActiveExplorer().CommandBars;
                Office.CommandBar bar;
                try { bar = commandBars["MailGuardStatus"]; }
                catch { bar = commandBars.Add("MailGuardStatus", Office.MsoBarPosition.msoBarTop, false, true); }

                if (infoButton == null)
                {   
                    infoButton = (Office.CommandBarButton)bar.Controls.Add(
                        Office.MsoControlType.msoControlButton,
                        Type.Missing, Type.Missing, Type.Missing, true);
                    infoButton.Style = Office.MsoButtonStyle.msoButtonIconAndCaption;
                    infoButton.Tag = "MailGuardInfo";
                }

                if (showLinksButton == null)
                {
                    showLinksButton = (Office.CommandBarButton)bar.Controls.Add(
                        Office.MsoControlType.msoControlButton,
                        Type.Missing, Type.Missing, Type.Missing, true);
                    showLinksButton.Style = Office.MsoButtonStyle.msoButtonCaption;
                    showLinksButton.Caption = "👁️ Show Hidden Links";
                    showLinksButton.Tag = "ShowLinksButton";
                    showLinksButton.Click += ToggleHiddenLinks_Click;
                }

                if (contributeButton == null)
                {
                    contributeButton = (Office.CommandBarButton)bar.Controls.Add(
                        Office.MsoControlType.msoControlButton,
                        Type.Missing, Type.Missing, Type.Missing, true);
                    contributeButton.Style = Office.MsoButtonStyle.msoButtonCaption;
                    contributeButton.Caption = "✉️ Đóng góp Email/Domain";
                    contributeButton.Tag = "ContributeButton";
                    contributeButton.Click += ContributeButton_Click;
                }

                bar.Visible = true;
            }
            catch (Exception ex) { Debug.WriteLine("AddToolbarButtons error: " + ex.ToString()); }
        }

        private void ContributeButton_Click(Office.CommandBarButton Ctrl, ref bool CancelDefault)
        {
            try
            {
                string input = Microsoft.VisualBasic.Interaction.InputBox(
                    "Nhập email, domain hoặc URL muốn đề xuất:",
                    "Đóng góp cho MailGuard",
                    "");

                if (!string.IsNullOrWhiteSpace(input))
                {
                    string machineName = Environment.MachineName;
                    string ipAddress = GetLocalIPAddress();

                    EmailListManager.AddProposalSafe(new EmailListItem
                    {
                        type = DetectType(input),
                        value = input,
                        note = "Đề xuất từ user",
                        machine = machineName,
                        ip = ipAddress
                    });

                    MessageBox.Show(
                        $"Cảm ơn! Đề xuất của bạn đã được lưu.\n\nMáy: {machineName}\nIP: {ipAddress}",
                        "MailGuard"
                    );
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi đóng góp: " + ex.Message, "MailGuard");
            }
        }


        private string DetectType(string value)
        {
            if (value.Contains("@")) return "exact";
            if (value.Contains(".")) return "domain";
            return "url";
        }
        private void Explorer_SelectionChange()
        {
            try
            {
                if (isRestoring) return;

                Outlook.Selection selection = currentExplorer?.Selection;
                if (selection != null && selection.Count > 0)
                {
                    object selectedItem = selection[1];
                    if (selectedItem is Outlook.MailItem mail)
                    {
                        string entryID = null;
                        try { entryID = mail.EntryID; } catch { entryID = null; }

                        if (!string.IsNullOrEmpty(entryID) && entryID != lastCheckedEntryID)
                        {
                            lastCheckedEntryID = entryID;
                            ShowEmailStatus("🔍 Đang kiểm tra người gửi...", "#9E9E9E");

                            pendingEntryID = entryID;
                            selectionTimer.Stop();
                            selectionTimer.Start();
                        }
                    }
                }
            }
            catch (Exception ex) { Debug.WriteLine("SelectionChange error: " + ex.ToString()); }
        }

        private void SelectionTimer_Tick(object sender, EventArgs e)
        {
            try
            {
                selectionTimer.Stop();
                if (string.IsNullOrEmpty(pendingEntryID)) return;
                ProcessEmailSync(pendingEntryID);
                pendingEntryID = null;
            }
            catch (Exception ex) { Debug.WriteLine("SelectionTimer_Tick error: " + ex.ToString()); }
        }

        private void ProcessEmailSync(string entryID)
        {
            Outlook.MailItem mail = null;
            try
            {
                lock (comLock)
                {
                    try { mail = Application.Session.GetItemFromID(entryID) as Outlook.MailItem; }
                    catch (COMException comEx)
                    {
                        Debug.WriteLine("COM error getting MailItem (sync): " + comEx.ToString());
                        ShowEmailStatus("❌ Lỗi: Không thể truy cập email.", "#E53935");
                        return;
                    }
                }

                if (mail == null)
                {
                    ShowEmailStatus("❌ Không tìm thấy email.", "#E53935");
                    return;
                }

                string senderEmail = GetSenderEmailAddressSafe(mail);

                EmailCheckResult checkResult;
                try { checkResult = emailChecker.CheckEmail(senderEmail); }
                catch
                {
                    checkResult = new EmailCheckResult
                    {
                        Status = "LỖI",
                        Title = "Lỗi",
                        Message = "Không thể kiểm tra người gửi",
                        ColorCode = "#9E9E9E"
                    };
                }

                ShowEmailStatus($"{checkResult.Title}: {checkResult.Message} ({senderEmail})", checkResult.ColorCode);

                if (showHiddenLinks)
                {
                    string id = null;
                    try { id = mail.EntryID; } catch { id = null; }
                    if (!string.IsNullOrEmpty(id) && !OriginalHtmlCache.ContainsKey(id))
                    {
                        ShowHiddenLinks(mail);
                    }
                }
            }
            catch (Exception ex) { Debug.WriteLine("ProcessEmailSync error: " + ex.ToString()); }
            finally
            {
                if (mail != null) { try { Marshal.ReleaseComObject(mail); } catch { } mail = null; }
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private string GetSenderEmailAddressSafe(Outlook.MailItem mail)
        {
            if (mail == null) return "(Không xác định)";
            try
            {
                Outlook.AddressEntry sender = null;
                try { sender = mail.Sender; } catch { sender = null; }

                if (sender != null)
                {
                    var userType = sender.AddressEntryUserType;
                    if (userType == Outlook.OlAddressEntryUserType.olExchangeUserAddressEntry
                        || userType == Outlook.OlAddressEntryUserType.olExchangeRemoteUserAddressEntry)
                    {
                        try { var exch = sender.GetExchangeUser(); if (exch != null && !string.IsNullOrEmpty(exch.PrimarySmtpAddress)) return exch.PrimarySmtpAddress; } catch { }
                    }
                    try { if (!string.IsNullOrEmpty(sender.Address)) return sender.Address; } catch { }
                }

                if (!string.IsNullOrEmpty(mail.SenderEmailAddress)) return mail.SenderEmailAddress;
                if (mail.SendUsingAccount != null && !string.IsNullOrEmpty(mail.SendUsingAccount.SmtpAddress)) return mail.SendUsingAccount.SmtpAddress;
                var current = mail.Session?.CurrentUser;
                if (current != null && !string.IsNullOrEmpty(current.Address)) return current.Address;
            }
            catch (Exception ex) { Debug.WriteLine("GetSenderEmailAddressSafe error: " + ex.ToString()); }
            return "(Không xác định)";
        }

        private void ShowEmailStatus(string message, string colorCode)
        {
            try
            {
                Office.CommandBars commandBars = this.Application.ActiveExplorer().CommandBars;
                Office.CommandBar bar;
                try { bar = commandBars["MailGuardStatus"]; }
                catch { bar = commandBars.Add("MailGuardStatus", Office.MsoBarPosition.msoBarTop, Type.Missing, true); }

                infoButton.Caption = message.Replace("\n", " | ");
                switch (colorCode)
                {
                    case "#43A047": infoButton.FaceId = 80; break;
                    case "#E53935": infoButton.FaceId = 1089; break;
                    case "#FBC02D": infoButton.FaceId = 487; break;
                    case "#9E9E9E": infoButton.FaceId = 59; break;
                    default: infoButton.FaceId = 59; break;
                }

                bar.Visible = true;
            }
            catch (Exception ex) { Debug.WriteLine("ShowEmailStatus error: " + ex.Message); }
        }

        private void ToggleHiddenLinks_Click(Office.CommandBarButton Ctrl, ref bool CancelDefault)
        {
            try
            {
                showHiddenLinks = !showHiddenLinks;
                showLinksButton.Caption = showHiddenLinks ? "🙈 Hide Hidden Links" : "👁️ Show Hidden Links";

                if (!showHiddenLinks) RestoreAllModifiedEmails();
                else
                {
                    Outlook.Selection sel = currentExplorer?.Selection;
                    if (sel != null && sel.Count > 0 && sel[1] is Outlook.MailItem mail)
                    {
                        string id = null;
                        try { id = mail.EntryID; } catch { id = null; }
                        if (!string.IsNullOrEmpty(id) && !OriginalHtmlCache.ContainsKey(id)) ShowHiddenLinks(mail);
                    }
                }
            }
            catch (Exception ex) { Debug.WriteLine("ToggleHiddenLinks error: " + ex.ToString()); }
        }

        private void ShowHiddenLinks(Outlook.MailItem mail)
        {
            if (mail == null) return;

            string entryId = null;
            try { entryId = mail.EntryID; } catch { entryId = null; }
            if (string.IsNullOrEmpty(entryId)) return;

            if (OriginalHtmlCache.ContainsKey(entryId) || ItemIsMarkedModified(mail)) return;

            string originalHtml = "";
            try { originalHtml = mail.HTMLBody; } catch { originalHtml = ""; }
            OriginalHtmlCache[entryId] = originalHtml;
            SaveOriginalHtmlToItem(mail, originalHtml);

            string modified = Regex.Replace(originalHtml, "<a\\s+[^>]*href\\s*=\\s*['\"]([^'\"]+)['\"][^>]*>(.*?)</a>",
                "<a href=\"$1\">$2</a> <span style='color:gray;font-size:smaller'>(🔗 $1)</span>", RegexOptions.IgnoreCase);
            modified = Regex.Replace(modified, "<img\\s+[^>]*src\\s*=\\s*['\"]([^'\"]+)['\"][^>]*>",
                "<img src=\"$1\" style='border:1px solid #ccc'> <span style='color:gray;font-size:smaller'>(🖼️ $1)</span>", RegexOptions.IgnoreCase);

            try { mail.HTMLBody = modified; mail.Save(); } catch { }
        }

        private void SaveOriginalHtmlToItem(Outlook.MailItem mail, string originalHtml)
        {
            try
            {
                if (mail == null) return;
                var up = mail.UserProperties.Find(MailGuardOriginalHtmlProp) ?? mail.UserProperties.Add(MailGuardOriginalHtmlProp, Outlook.OlUserPropertyType.olText, true);
                up.Value = originalHtml ?? "";

                var flag = mail.UserProperties.Find(MailGuardModifiedFlagProp) ?? mail.UserProperties.Add(MailGuardModifiedFlagProp, Outlook.OlUserPropertyType.olYesNo, false);
                flag.Value = true;

                try { mail.Save(); } catch { }
            }
            catch { }
        }

        private bool ItemIsMarkedModified(Outlook.MailItem mail)
        {
            try
            {
                var flag = mail.UserProperties.Find(MailGuardModifiedFlagProp);
                if (flag != null) return Convert.ToBoolean(flag.Value);
            }
            catch { }
            return false;
        }

        private void RemoveOriginalPropertiesFromItem(Outlook.MailItem mail)
        {
            try
            {
                var up = mail.UserProperties.Find(MailGuardOriginalHtmlProp); if (up != null) up.Delete();
                var flag = mail.UserProperties.Find(MailGuardModifiedFlagProp); if (flag != null) flag.Delete();
                try { mail.Save(); } catch { }
            }
            catch { }
        }

        private bool TryGetOriginalHtmlFromItem(Outlook.MailItem mail, out string originalHtml)
        {
            originalHtml = null;
            try { var up = mail.UserProperties.Find(MailGuardOriginalHtmlProp); if (up != null) { originalHtml = up.Value as string ?? ""; return true; } }
            catch { }
            return false;
        }

        private void RestoreAllModifiedEmails()
        {
            isRestoring = true;
            var restored = new List<string>();
            var keys = new List<string>(OriginalHtmlCache.Keys);

            foreach (var id in keys)
            {
                Outlook.MailItem mail = null;
                try
                {
                    lock (comLock) { mail = Application.Session.GetItemFromID(id) as Outlook.MailItem; }
                    if (mail != null)
                    {
                        if (OriginalHtmlCache.TryGetValue(id, out var orig)) { mail.HTMLBody = orig; mail.Save(); }
                        RemoveOriginalPropertiesFromItem(mail);
                        restored.Add(id);
                    }
                }
                catch { }
                finally { if (mail != null) { try { Marshal.ReleaseComObject(mail); } catch { } mail = null; } }
            }

            foreach (var id in restored) OriginalHtmlCache.Remove(id);
            restored.Clear();

            // scan folders (Inbox, Sent, Drafts)
            try
            {
                var session = Application.Session;
                var inbox = session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox) as Outlook.MAPIFolder;
                var sent = session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderSentMail) as Outlook.MAPIFolder;
                var drafts = session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderDrafts) as Outlook.MAPIFolder;
                Action<Outlook.MAPIFolder> scanFolder = folder =>
                {
                    if (folder == null) return;
                    Outlook.Items items = folder.Items;
                    int count = items.Count;
                    for (int i = 1; i <= count; i++)
                    {
                        Outlook.MailItem m = null;
                        try
                        {
                            if (items[i] is Outlook.MailItem mi) m = mi;
                            if (m != null && ItemIsMarkedModified(m))
                            {
                                if (TryGetOriginalHtmlFromItem(m, out var orig))
                                {
                                    m.HTMLBody = orig ?? "";
                                    RemoveOriginalPropertiesFromItem(m);
                                }
                            }
                        }
                        catch { }
                        finally { if (m != null) { try { Marshal.ReleaseComObject(m); } catch { } m = null; } }
                    }
                };

                scanFolder(inbox);
                scanFolder(sent);
                scanFolder(drafts);
            }
            catch { }

            isRestoring = false;
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
        private string GetLocalIPAddress()
        {
            try
            {
                var host = System.Net.Dns.GetHostEntry(System.Net.Dns.GetHostName());
                foreach (var ip in host.AddressList)
                {
                    if (ip.AddressFamily == System.Net.Sockets.AddressFamily.InterNetwork)
                    {
                        return ip.ToString();
                    }
                }
                return "N/A";
            }
            catch
            {
                return "N/A";
            }
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            try
            {
                if (selectionTimer != null) { selectionTimer.Stop(); selectionTimer.Tick -= SelectionTimer_Tick; selectionTimer.Dispose(); selectionTimer = null; }
                try { RestoreAllModifiedEmails(); } catch { }
                if (currentExplorer != null) { currentExplorer.SelectionChange -= Explorer_SelectionChange; currentExplorer = null; }
            }
            catch { }
        }

        #region VSTO generated code
        private void InternalStartup()
        {
            this.Startup += ThisAddIn_Startup;
            this.Shutdown += ThisAddIn_Shutdown;
        }
        #endregion
    }

    public static class EmailListManager
    {
        //public static readonly string ProposalFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "proposals.json");
        public static readonly string ProposalFile = @"\\192.168.0.101\EmailListStorage\proposals.json";

        // Đọc toàn bộ danh sách hiện tại
        public static List<EmailListItem> LoadProposals()
        {
            if (!File.Exists(ProposalFile)) return new List<EmailListItem>();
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

        // 🔐 Hàm ghi an toàn (đọc lại, hợp nhất, ghi qua file tạm)
        public static void AddProposalSafe(EmailListItem newItem)
        {
            lock (typeof(EmailListManager)) // thread-safe trong cùng máy
            {
                List<EmailListItem> currentList;

                // B1: đọc lại file mới nhất
                if (File.Exists(ProposalFile))
                {
                    try
                    {
                        string latestJson = File.ReadAllText(ProposalFile);
                        currentList = JsonConvert.DeserializeObject<List<EmailListItem>>(latestJson)
                                      ?? new List<EmailListItem>();
                    }
                    catch
                    {
                        currentList = new List<EmailListItem>();
                    }
                }
                else
                {
                    currentList = new List<EmailListItem>();
                }

                // B2: thêm item mới
                currentList.Add(newItem);

                // B3: ghi ra file tạm
                string tempFile = ProposalFile + ".tmp";
                string json = JsonConvert.SerializeObject(currentList, Formatting.Indented);
                File.WriteAllText(tempFile, json);

                // B4: thay thế file gốc
                File.Copy(tempFile, ProposalFile, true);
                File.Delete(tempFile);
            }
        }
    }
}
