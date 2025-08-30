# generate_powershell_email_script.py

def generate_script(email):
    ps_script = f"""
 _____                   _  _  ______                          _____  _            _  _  
|  ___|                 (_)| | | ___ \                        /  ___|| |          | || | 
| |__  _ __ ___    __ _  _ | | | |_/ /___ __      __ ___  _ __\ `--. | |__    ___ | || | 
|  __|| '_ ` _ \  / _` || || | |  __// _ \\ \ /\ / // _ \| '__|`--. \| '_ \  / _ \| || | 
| |___| | | | | || (_| || || | | |  | (_) |\ V  V /|  __/| |  /\__/ /| | | ||  __/| || | 
\____/|_| |_| |_| \__,_||_||_| \_|   \___/  \_/\_/  \___||_|  \____/ |_| |_| \___||_||_| 
                                                                                         
                                                                                         
# 1.0. Connect to Exchange Online
===========================================================================

Connect-ExchangeOnline -UserPrincipalName *********

===========================================================================
# 1.2. Get Inbox Rules for Specific Mailbox
===========================================================================

Get-InboxRule -Mailbox {email} | Select Name, Description, Priority, Enabled

===========================================================================
# 1.3 Get Inbox Rules for Specific Mailbox
===========================================================================

$user = "{email}"
Get-InboxRule -Mailbox $user | Select-Object @{{Name="User";Expression={{$user}}}}, Name, Priority, Enabled, Description, From, SubjectContainsWords, MoveToFolder

===========================================================================
# 1.4 Check if the user has Full Access to other mailboxes
===========================================================================

Get-Mailbox | Where-Object {{
    (Get-MailboxPermission -Identity $_.PrimarySmtpAddress | Where-Object {{
        $_.User -eq "{email}" -and $_.AccessRights -contains "FullAccess"
    }})
}}

===========================================================================
# 1.5 Check if the user has Send As permissions
===========================================================================

Get-Mailbox | Where-Object {{
    (Get-RecipientPermission -Identity $_.PrimarySmtpAddress -ErrorAction SilentlyContinue | Where-Object {{
        $_.Trustee -eq "{email}" -and $_.AccessRights -contains "SendAs"
    }})
}}

===========================================================================
# 1.6 Check if the user has mailbox folder permissions (like Inbox access)
===========================================================================

Get-Mailbox | ForEach-Object {{
    $mailbox = $_.PrimarySmtpAddress
    Try {{
        $perms = Get-MailboxFolderPermission -Identity "$mailbox:\\Inbox" -ErrorAction Stop
        $perms | Where-Object {{ $_.User -eq "{email}" }}
    }} Catch {{}}
}}

===========================================================================
# 2.0 Get Inbox Rules for All Mailboxes
===========================================================================

Get-Mailbox -RecipientTypeDetails UserMailbox | ForEach-Object {{
    $mailbox = $_.PrimarySmtpAddress
    Write-Output "Rules for mailbox: $mailbox"
    Get-InboxRule -Mailbox $mailbox | Select Name, Description, Priority, Enabled
}}

===========================================================================
# 2.1 Get Detailed Inbox Rules for All Users
===========================================================================

Get-Mailbox -ResultSize Unlimited | ForEach-Object {{
    $user = $_.UserPrincipalName
    Get-InboxRule -Mailbox $_.Identity | Select-Object @{{
        Name="User"; Expression={{$user}}
    }}, Name, Priority, Enabled, Description, From, SubjectContainsWords, MoveToFolder
}}

===========================================================================

"""
    return ps_script

if __name__ == "__main__":
    user_email = input("Enter the email address (e.g., user@domain.com): ").strip()
    script_output = generate_script(user_email)

    filename = "powershell_script.txt"
    with open(filename, "w", encoding="utf-8") as f:
        f.write(script_output)

    print(f"\nPowerShell script written to: {filename}")
