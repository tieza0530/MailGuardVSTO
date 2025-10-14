using System;
using System.Collections.Generic;
using System.Windows.Forms;
using MailGuardVSTO;

public class ProposalManagerForm : Form
{
    private DataGridView dgvProposals;
    private Button btnAccept;
    private Button btnReject;

    private List<EmailListItem> proposals;

    public ProposalManagerForm()
    {
        Text = "Quản lý đề xuất Email/Domain/URL";
        Width = 600; Height = 400;

        dgvProposals = new DataGridView { Dock = DockStyle.Top, Height = 300, AutoGenerateColumns = true };
        btnAccept = new Button { Text = "Chấp nhận", Dock = DockStyle.Left, Width = 100 };
        btnReject = new Button { Text = "Từ chối", Dock = DockStyle.Right, Width = 100 };

        Controls.Add(dgvProposals);
        Controls.Add(btnAccept);
        Controls.Add(btnReject);

        proposals = EmailListStorage.LoadProposals();
        dgvProposals.DataSource = proposals;

        btnAccept.Click += BtnAccept_Click;
        btnReject.Click += BtnReject_Click;
    }

    private void BtnAccept_Click(object sender, EventArgs e)
    {
        var emailLists = EmailListStorage.LoadLists();
        foreach (DataGridViewRow row in dgvProposals.SelectedRows)
        {
            if (row.DataBoundItem is EmailListItem p)
            {
                if (p.type == "whitelist") emailLists.whitelist.Add(p);
                else emailLists.blacklist.Add(p);

                proposals.Remove(p);
            }
        }

        EmailListStorage.SaveLists(emailLists);
        EmailListStorage.SaveProposals(proposals);
        dgvProposals.DataSource = null;
        dgvProposals.DataSource = proposals;
    }

    private void BtnReject_Click(object sender, EventArgs e)
    {
        foreach (DataGridViewRow row in dgvProposals.SelectedRows)
        {
            if (row.DataBoundItem is EmailListItem p)
            {
                proposals.Remove(p);
            }
        }
        EmailListStorage.SaveProposals(proposals);
        dgvProposals.DataSource = null;
        dgvProposals.DataSource = proposals;
    }

    private void InitializeComponent()
    {
            this.SuspendLayout();
            // 
            // ProposalManagerForm
            // 
            this.ClientSize = new System.Drawing.Size(504, 223);
            this.Name = "ProposalManagerForm";
            this.ResumeLayout(false);

    }
}
