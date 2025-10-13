using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace MailGuardVSTO
{
    public partial class ThisAddIn
    {
        private Outlook.Explorer currentExplorer;
        private Office.CommandBarButton infoButton;
        private Office.CommandBarButton showLinksButton;
        private string lastCheckedEntryID = null;
        private bool showHiddenLinks = false;
        private readonly EmailChecker emailChecker = new EmailChecker();

        // cache: entryID -> original HTML
        private readonly Dictionary<string, string> OriginalHtmlCache = new Dictionary<string, string>();

        // debounce timer for selection changes (runs on UI thread)
        private System.Windows.Forms.Timer selectionTimer;
        private string pendingEntryID = null;

        // COM lock for small critical sections
        private readonly object comLock = new object();

        // flag while restoring to avoid re-entrancy
        private bool isRestoring = false;

        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            try
            {
                currentExplorer = this.Application.ActiveExplorer();
                if (currentExplorer != null)
                    currentExplorer.SelectionChange += Explorer_SelectionChange;

                selectionTimer = new System.Windows.Forms.Timer();
                selectionTimer.Interval = 600; // ms
                selectionTimer.Tick += SelectionTimer_Tick;

                // restore any persisted modifications from previous session
                try
                {
                    RestoreAllModifiedEmails();
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("Startup restore error: " + ex.ToString());
                }

                Debug.WriteLine("MailGuard started successfully.");
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Startup error: " + ex.ToString());
            }
        }


        private void Explorer_SelectionChange()
        {
            try
            {
                if (isRestoring) return; // don't react while restoring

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
            catch (Exception ex)
            {
                Debug.WriteLine("SelectionChange error: " + ex.ToString());
            }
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
            catch (Exception ex)
            {
                Debug.WriteLine("SelectionTimer_Tick error: " + ex.ToString());
            }
        }

        private void ProcessEmailSync(string entryID)
        {
            Outlook.MailItem mail = null;
            try
            {
                lock (comLock)
                {
                    try
                    {
                        mail = Application.Session.GetItemFromID(entryID) as Outlook.MailItem;
                    }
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

                // read sender safely BEFORE accessing attachments or HTML
                string senderEmail = GetSenderEmailAddressSafe(mail);

                // check sender
                EmailCheckResult checkResult;
                try
                {
                    checkResult = emailChecker.CheckEmail(senderEmail);
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("emailChecker.CheckEmail error: " + ex.ToString());
                    checkResult = new EmailCheckResult
                    {
                        Status = "LỖI",
                        Title = "Lỗi",
                        Message = "Không thể kiểm tra người gửi",
                        ColorCode = "#9E9E9E"
                    };
                }

                // show status
                ShowEmailStatus($"{checkResult.Title}: {checkResult.Message} ({senderEmail})", checkResult.ColorCode);

                // If feature is on, apply to this mail (but only once per mail)
                if (showHiddenLinks)
                {
                    try
                    {
                        // Only modify if we haven't modified this mail yet
                        string id = null;
                        try { id = mail.EntryID; } catch { id = null; }

                        if (!string.IsNullOrEmpty(id) && !OriginalHtmlCache.ContainsKey(id))
                        {
                            ShowHiddenLinks(mail); // will save original html and modify
                        }
                        else
                        {
                            Debug.WriteLine("Mail already modified or no entryID — skipping modify.");
                        }
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("ShowHiddenLinks error (sync): " + ex.ToString());
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ProcessEmailSync general error: " + ex.ToString());
            }
            finally
            {
                if (mail != null)
                {
                    try { Marshal.ReleaseComObject(mail); } catch { }
                    mail = null;
                }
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
                    try
                    {
                        var userType = sender.AddressEntryUserType;
                        if (userType == Outlook.OlAddressEntryUserType.olExchangeUserAddressEntry
                            || userType == Outlook.OlAddressEntryUserType.olExchangeRemoteUserAddressEntry)
                        {
                            try
                            {
                                var exch = sender.GetExchangeUser();
                                if (exch != null && !string.IsNullOrEmpty(exch.PrimarySmtpAddress))
                                    return exch.PrimarySmtpAddress;
                            }
                            catch { /* ignore */ }
                        }

                        try
                        {
                            if (!string.IsNullOrEmpty(sender.Address))
                                return sender.Address;
                        }
                        catch { /* ignore */ }
                    }
                    catch { /* ignore */ }
                }

                try
                {
                    if (!string.IsNullOrEmpty(mail.SenderEmailAddress))
                        return mail.SenderEmailAddress;
                }
                catch { /* ignore */ }

                try
                {
                    if (mail.SendUsingAccount != null && !string.IsNullOrEmpty(mail.SendUsingAccount.SmtpAddress))
                        return mail.SendUsingAccount.SmtpAddress;
                }
                catch { /* ignore */ }

                try
                {
                    var current = mail.Session?.CurrentUser;
                    if (current != null && !string.IsNullOrEmpty(current.Address))
                        return current.Address;
                }
                catch { /* ignore */ }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("GetSenderEmailAddressSafe error: " + ex.ToString());
            }

            return "(Không xác định)";
        }

        private void CheckEmailSafety(Outlook.MailItem mail)
        {
            try
            {
                string senderEmail = GetSenderEmailAddressSafe(mail);
                var result = emailChecker.CheckEmail(senderEmail);
                ShowEmailStatus($" {result.Title}: {result.Message} ({senderEmail})", result.ColorCode);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("CheckEmailSafety error: " + ex.Message);
                ShowEmailStatus("❌ Lỗi kiểm tra người gửi.", "#E53935");
            }
        }

        private void ShowEmailStatus(string message, string colorCode)
        {
            try
            {
                Office.CommandBars commandBars = this.Application.ActiveExplorer().CommandBars;
                Office.CommandBar bar;
                try
                {
                    bar = commandBars["MailGuardStatus"];
                }
                catch
                {
                    bar = commandBars.Add("MailGuardStatus", Office.MsoBarPosition.msoBarTop, System.Type.Missing, true);
                    bar.Visible = true;
                }

                if (infoButton == null)
                {
                    infoButton = (Office.CommandBarButton)bar.Controls.Add(
                        Office.MsoControlType.msoControlButton,
                        System.Type.Missing, System.Type.Missing, System.Type.Missing, true);
                    infoButton.Style = Office.MsoButtonStyle.msoButtonIconAndCaption;
                    infoButton.Tag = "MailGuardInfo";
                }

                if (showLinksButton == null)
                {
                    showLinksButton = (Office.CommandBarButton)bar.Controls.Add(
                        Office.MsoControlType.msoControlButton,
                        System.Type.Missing, System.Type.Missing, System.Type.Missing, true);
                    showLinksButton.Style = Office.MsoButtonStyle.msoButtonCaption;
                    showLinksButton.Caption = "👁️ Show Hidden Links";
                    showLinksButton.Tag = "ShowLinksButton";
                    showLinksButton.Click += new Office._CommandBarButtonEvents_ClickEventHandler(ToggleHiddenLinks_Click);
                }

                infoButton.Caption = message.Replace("\n", " | ");
                switch (colorCode)
                {
                    case "#43A047": infoButton.FaceId = 80; break; // ✅ OK
                    case "#E53935": infoButton.FaceId = 1089; break; // ⚠️
                    case "#FBC02D": infoButton.FaceId = 487; break; // ❓
                    case "#9E9E9E": infoButton.FaceId = 59; break;  // ⏳
                    default: infoButton.FaceId = 59; break;
                }
                bar.Visible = true;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ShowEmailStatus error: " + ex.Message);
            }
        }

        private void ToggleHiddenLinks_Click(Office.CommandBarButton Ctrl, ref bool CancelDefault)
        {
            try
            {
                // flip
                showHiddenLinks = !showHiddenLinks;
                showLinksButton.Caption = showHiddenLinks ? "🙈 Hide Hidden Links" : "👁️ Show Hidden Links";

                if (!showHiddenLinks)
                {
                    // restore ALL modified mails
                    RestoreAllModifiedEmails();
                }
                else
                {
                    // apply to currently selected mail (ProcessEmailSync will also apply on selection change)
                    Outlook.Selection sel = currentExplorer?.Selection;
                    if (sel != null && sel.Count > 0 && sel[1] is Outlook.MailItem mail)
                    {
                        // only modify if not already modified
                        string id = null;
                        try { id = mail.EntryID; } catch { id = null; }
                        if (!string.IsNullOrEmpty(id) && !OriginalHtmlCache.ContainsKey(id))
                        {
                            ShowHiddenLinks(mail);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ToggleHiddenLinks error: " + ex.ToString());
            }
        }
        // --- Thêm helper mới ở trong class ThisAddIn ---

        private const string MailGuardOriginalHtmlProp = "MailGuardOriginalHtml";
        private const string MailGuardModifiedFlagProp = "MailGuardModified";

        private void SaveOriginalHtmlToItem(Outlook.MailItem mail, string originalHtml)
        {
            try
            {
                if (mail == null) return;
                // Add or update text property
                Outlook.UserProperty up = mail.UserProperties.Find(MailGuardOriginalHtmlProp);
                if (up == null)
                {
                    up = mail.UserProperties.Add(MailGuardOriginalHtmlProp, Outlook.OlUserPropertyType.olText, true);
                }
                up.Value = originalHtml ?? "";
                // Flag that we modified it
                Outlook.UserProperty flag = mail.UserProperties.Find(MailGuardModifiedFlagProp);
                if (flag == null)
                {
                    flag = mail.UserProperties.Add(MailGuardModifiedFlagProp, Outlook.OlUserPropertyType.olYesNo, false);
                }
                flag.Value = true;
                try { mail.Save(); } catch (Exception ex) { Debug.WriteLine("Warning: Save() after storing original property may fail: " + ex); }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("SaveOriginalHtmlToItem error: " + ex.ToString());
            }
        }

        private bool TryGetOriginalHtmlFromItem(Outlook.MailItem mail, out string originalHtml)
        {
            originalHtml = null;
            try
            {
                if (mail == null) return false;
                var up = mail.UserProperties.Find(MailGuardOriginalHtmlProp);
                if (up != null)
                {
                    originalHtml = up.Value as string ?? "";
                    return true;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TryGetOriginalHtmlFromItem error: " + ex.ToString());
            }
            return false;
        }

        private bool ItemIsMarkedModified(Outlook.MailItem mail)
        {
            try
            {
                if (mail == null) return false;
                var flag = mail.UserProperties.Find(MailGuardModifiedFlagProp);
                if (flag != null)
                {
                    try { return Convert.ToBoolean(flag.Value); } catch { return false; }
                }
            }
            catch { }
            return false;
        }

        private void RemoveOriginalPropertiesFromItem(Outlook.MailItem mail)
        {
            try
            {
                if (mail == null) return;
                var up = mail.UserProperties.Find(MailGuardOriginalHtmlProp);
                if (up != null) up.Delete();
                var flag = mail.UserProperties.Find(MailGuardModifiedFlagProp);
                if (flag != null) flag.Delete();
                try { mail.Save(); } catch (Exception ex) { Debug.WriteLine("Warning: Save() after removing original property may fail: " + ex); }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("RemoveOriginalPropertiesFromItem error: " + ex.ToString());
            }
        }

        // --- Sửa ShowHiddenLinks để dùng property bền vững ---
        private void ShowHiddenLinks(Outlook.MailItem mail)
        {
            if (mail == null) return;

            string entryId = null;
            try { entryId = mail.EntryID; } catch { entryId = null; }

            if (string.IsNullOrEmpty(entryId))
            {
                Debug.WriteLine("No EntryID — cannot cache/modify safely. Skipping.");
                return;
            }

            // If it's already modified (either in-memory cache or item property), skip
            if (OriginalHtmlCache.ContainsKey(entryId) || ItemIsMarkedModified(mail))
            {
                Debug.WriteLine("Already modified (cached or flagged) — skipping modification for: " + entryId);
                return;
            }

            string originalHtml = null;
            try
            {
                try { originalHtml = mail.HTMLBody; } catch (COMException comReadEx) { Debug.WriteLine("COM reading HTMLBody (cache) failed: " + comReadEx.ToString()); originalHtml = null; }

                if (originalHtml == null) originalHtml = "";

                // cache in-memory
                OriginalHtmlCache[entryId] = originalHtml;

                // persist original to item so we can restore after restart
                SaveOriginalHtmlToItem(mail, originalHtml);

                // Build modified HTML (same logic)
                string modified = originalHtml;

                modified = Regex.Replace(modified, "<a\\s+[^>]*href\\s*=\\s*['\"]([^'\"]+)['\"][^>]*>(.*?)</a>",
                    "<a href=\"$1\">$2</a> <span style='color:gray;font-size:smaller'>(🔗 $1)</span>",
                    RegexOptions.IgnoreCase);

                modified = Regex.Replace(modified, "<img\\s+[^>]*src\\s*=\\s*['\"]([^'\"]+)['\"][^>]*>",
                    "<img src=\"$1\" style='border:1px solid #ccc'> <span style='color:gray;font-size:smaller'>(🖼️ $1)</span>",
                    RegexOptions.IgnoreCase);

                try
                {
                    mail.HTMLBody = modified;
                    try { mail.Save(); } catch (Exception saveEx) { Debug.WriteLine("Warning: Save() after modify may fail: " + saveEx); }
                    Debug.WriteLine("Modified mail HTMLBody, cached original and persisted property for: " + entryId);
                }
                catch (COMException comWriteEx)
                {
                    Debug.WriteLine("COM write HTMLBody failed: " + comWriteEx.ToString());
                    try { OriginalHtmlCache.Remove(entryId); } catch { }
                    try { RemoveOriginalPropertiesFromItem(mail); } catch { }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ShowHiddenLinks error: " + ex.ToString());
                try { if (!string.IsNullOrEmpty(entryId)) OriginalHtmlCache.Remove(entryId); } catch { }
            }
        }

        // --- Sửa RestoreAllModifiedEmails để dùng property nếu cache trống --- 
        private void RestoreAllModifiedEmails()
        {
            // If nothing in-memory AND no Property scan requested, continue to attempt scanning folders.
            isRestoring = true;

            var restored = new List<string>();

            // First restore items we have cached in-memory
            var keys = new List<string>(OriginalHtmlCache.Keys);
            foreach (var id in keys)
            {
                Outlook.MailItem mail = null;
                try
                {
                    lock (comLock)
                    {
                        try
                        {
                            mail = Application.Session.GetItemFromID(id) as Outlook.MailItem;
                        }
                        catch (COMException comEx)
                        {
                            Debug.WriteLine("COM error getting MailItem for restore: " + comEx.ToString());
                            mail = null;
                        }
                    }

                    if (mail == null)
                    {
                        Debug.WriteLine("Cannot find mail to restore (cache): " + id);
                        restored.Add(id);
                        continue;
                    }

                    try
                    {
                        string orig = OriginalHtmlCache.ContainsKey(id) ? OriginalHtmlCache[id] : null;
                        if (orig != null)
                        {
                            mail.HTMLBody = orig;
                            try { mail.Save(); } catch (Exception saveEx) { Debug.WriteLine("Warning: Save() while restoring may fail: " + saveEx); }
                        }
                        // remove persisted properties as well
                        RemoveOriginalPropertiesFromItem(mail);
                        restored.Add(id);
                        Debug.WriteLine("Restored mail from cache: " + id);
                    }
                    catch (COMException comEx)
                    {
                        Debug.WriteLine("COM error while restoring HTMLBody for " + id + ": " + comEx.ToString());
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("Error while restoring HTMLBody for " + id + ": " + ex.ToString());
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("RestoreAllModifiedEmails loop error for " + id + ": " + ex.ToString());
                }
                finally
                {
                    if (mail != null)
                    {
                        try { Marshal.ReleaseComObject(mail); } catch { }
                        mail = null;
                    }
                }
            }

            // remove those restored ids from cache
            foreach (var id in restored)
            {
                try { OriginalHtmlCache.Remove(id); } catch { }
            }
            restored.Clear();

            // --- Next: scan common folders for items that are flagged (this covers after restart) ---
            try
            {
                // Helper to scan a folder (non-recursive for performance). You can expand recursion if you prefer.
                Action<Outlook.MAPIFolder> scanFolder = (folder) =>
                {
                    if (folder == null) return;
                    Outlook.Items items = null;
                    try
                    {
                        items = folder.Items;
                        // We cannot restrict by userproperty easily; iterate items but keep it reasonable
                        int count = items.Count;
                        for (int i = 1; i <= count; i++)
                        {
                            Outlook.MailItem m = null;
                            try
                            {
                                object o = items[i];
                                if (o is Outlook.MailItem mi)
                                {
                                    m = mi;
                                    if (ItemIsMarkedModified(m))
                                    {
                                        string orig;
                                        if (TryGetOriginalHtmlFromItem(m, out orig))
                                        {
                                            try
                                            {
                                                m.HTMLBody = orig ?? "";
                                                try { m.Save(); } catch (Exception saveEx) { Debug.WriteLine("Warning: Save() while restoring flagged item may fail: " + saveEx); }
                                                RemoveOriginalPropertiesFromItem(m);
                                                Debug.WriteLine("Restored flagged mail in folder " + folder.Name + " (EntryID: " + (m.EntryID ?? "(no id)") + ")");
                                            }
                                            catch (Exception ex)
                                            {
                                                Debug.WriteLine("Error restoring flagged item: " + ex.ToString());
                                            }
                                        }
                                    }
                                }
                            }
                            catch (Exception innerEx)
                            {
                                Debug.WriteLine("Error iterating items in folder " + folder.Name + ": " + innerEx.ToString());
                            }
                            finally
                            {
                                if (m != null) { try { Marshal.ReleaseComObject(m); } catch { } m = null; }
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("ScanFolder error for " + (folder?.Name ?? "(null)") + ": " + ex.ToString());
                    }
                    finally
                    {
                        if (items != null) { try { Marshal.ReleaseComObject(items); } catch { } items = null; }
                    }
                };

                // Scan Inbox, Sent Items, Drafts (safe subset). Expand as needed.
                var session = Application.Session;
                var inbox = session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox) as Outlook.MAPIFolder;
                var sent = session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderSentMail) as Outlook.MAPIFolder;
                var drafts = session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderDrafts) as Outlook.MAPIFolder;

                scanFolder(inbox);
                scanFolder(sent);
                scanFolder(drafts);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("RestoreAllModifiedEmails scanning error: " + ex.ToString());
            }

            isRestoring = false;
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            try
            {
                if (selectionTimer != null)
                {
                    selectionTimer.Stop();
                    selectionTimer.Tick -= SelectionTimer_Tick;
                    selectionTimer.Dispose();
                    selectionTimer = null;
                }

                // restore any modified mails on shutdown to be safe
                try { RestoreAllModifiedEmails(); } catch { }

                if (currentExplorer != null)
                {
                    currentExplorer.SelectionChange -= Explorer_SelectionChange;
                    currentExplorer = null;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Shutdown error: " + ex.Message);
            }
        }

        #region VSTO generated code
        private void InternalStartup()
        {
            this.Startup += ThisAddIn_Startup;
            this.Shutdown += ThisAddIn_Shutdown;
        }
        #endregion
    }
}
