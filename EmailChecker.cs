using System;
using System.Collections.Generic;
using System.Linq;

namespace MailGuardVSTO
{
    public class EmailCheckResult
    {
        public string Status { get; set; }
        public string Title { get; set; }
        public string Message { get; set; }
        public string ClassName { get; set; }
        public string ColorCode { get; set; }  // 🎨 thêm mã màu dùng cho thanh cảnh báo
    }

    public class EmailListItem
    {
        public string type { get; set; }
        public string value { get; set; }
        public string note { get; set; }
    }

    public class EmailLists
    {
        public List<EmailListItem> whitelist { get; set; }
        public List<EmailListItem> blacklist { get; set; }
    }

    public class EmailChecker
    {
        private EmailLists emailLists;

        public EmailChecker()
        {
            LoadEmailLists();
        }

        private void LoadEmailLists()
        {
            emailLists = new EmailLists
            {
                blacklist = new List<EmailListItem>
                {
                    new EmailListItem { type = "exact", value = "1234@gmai.com", note = "Email nguy hiểm" },
                    new EmailListItem { type = "domain", value = "noreply.vn@vinfastauto.com", note = "Lừa đảo" },
                    new EmailListItem { type = "exact" , value = "popcase.service@gmail.com", note = "12"},
                     new EmailListItem { type = "domain" , value = "accounts.google.com", note = "12"}
                },
                whitelist = new List<EmailListItem>
                {
                    new EmailListItem { type = "exact", value = "sadssd@gmail.com", note = "Admin công ty" },
                    new EmailListItem { type = "domain", value = "fpt.edu.vn", note = "Domain công ty" },
                }
            };
        }

        public EmailCheckResult CheckEmail(string email)
        {
            if (string.IsNullOrEmpty(email))
            {
                return new EmailCheckResult
                {
                    Status = "LỖI",
                    Title = "Lỗi",
                    Message = "Không thể lấy địa chỉ email",
                    ClassName = "status-unknown",
                    ColorCode = "#9E9E9E"
                };
            }

            string normalizedEmail = email.ToLower().Trim();

            if (IsInList(normalizedEmail, emailLists.blacklist))
            {
                return new EmailCheckResult
                {
                    Status = "NGUY HIỂM",
                    Title = "CẢNH BÁO",
                    Message = "Người gửi nằm trong blacklist!",
                    ClassName = "status-danger",
                    ColorCode = "#E53935" // đỏ
                };
            }

            if (IsInList(normalizedEmail, emailLists.whitelist))
            {
                return new EmailCheckResult
                {
                    Status = "AN TOÀN",
                    Title = "Đáng tin cậy",
                    Message = "Người gửi nằm trong whitelist.",
                    ClassName = "status-safe",
                    ColorCode = "#43A047" // xanh lá
                };
            }

            return new EmailCheckResult
            {
                Status = "CHƯA XÁC ĐỊNH",
                Title = "Thận trọng",
                Message = "Người gửi không có trong danh sách.",
                ClassName = "status-unknown",
                ColorCode = "#FBC02D" // vàng
            };
        }

        private bool IsInList(string email, List<EmailListItem> list)
        {
            if (list == null || list.Count == 0)
                return false;

            return list.Any(item =>
            {
                if (item.type == "exact")
                    return email.Equals(item.value.ToLower());
                else if (item.type == "domain")
                {
                    string domain = item.value.ToLower();
                    return email.EndsWith(domain) || email.Contains("@" + domain);
                }
                return false;
            });
        }


        public void ReloadLists()
        {
            LoadEmailLists();
        }
    }
}
