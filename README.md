# Active Directory Password Expiry Notifier (`ADPEN`)

`ADPEN` (`v1.1.0`) queries Active Directory over Kerberos-signed/sealed Active Directory Web Services (`ADWS`, TCP `9389`) to identify enabled user accounts whose passwords will expire soon or have recently expired. It evaluates each user's Domain Controller-computed `msDS-UserPasswordExpiryTimeComputed` attribute—automatically honoring Fine-Grained Password Policies (PSOs), `PasswordNeverExpires`, and `[MS-ADTS]` §3.1.1.4.5.33 sentinel values—and delivers multipart (`text/plain` + `text/html`) email notifications along with an optional daily Helpdesk summary report.

---

## Security & Tier-0 Deployment Guidance

> **IMPORTANT — Do NOT Run on a Domain Controller:**
> Reading Active Directory password expiration attributes requires standard read-only domain permissions. **Never deploy or schedule `adpen.ps1` on a Tier-0 Domain Controller.** Run it on a dedicated Tier-1/Tier-2 member server or management host with `RSAT-AD-PowerShell` installed, executing under a least-privilege Group Managed Service Account (`EXAMPLE\svc-adpen$`).

1. **Immutable Signed Script + External Datafile:** Site configuration lives in `config.psd1` (parsed safely via `Import-PowerShellDataFile`, which prohibits arbitrary code execution). `adpen.ps1` never needs inline edits, preserving its Authenticode signature under `-ExecutionPolicy AllSigned`.
2. **Direct PowerShell Scheduled Task (No `.bat` / `.cmd` Wrappers):** Invoke `powershell.exe` directly from Windows Task Scheduler rather than wrapping execution in mutable batch scripts.
3. **Directory ACLs:** Restrict write permissions on the installation directory (for example, `C:\Program Files\ADPEN`) and `Templates\` strictly to `SYSTEM` and `Administrators`, granting `EXAMPLE\svc-adpen$` read-only access. Symlinks and NTFS reparse points inside `Templates\` are rejected at runtime.

---

## Quick Start

1. **Install Prerequisites on a Member Server:**
   ```powershell
   Install-WindowsFeature -Name RSAT-AD-PowerShell
   ```
2. **Stage Files & Create `config.psd1`:**
   Clone or copy this repository to `C:\Program Files\ADPEN`, then copy `config.example.psd1` to `config.psd1` (`config.psd1` is excluded via `.gitignore`):
   ```powershell
   Copy-Item -LiteralPath 'C:\Program Files\ADPEN\config.example.psd1' `
             -Destination 'C:\Program Files\ADPEN\config.psd1'
   ```
3. **Customize Branding & Settings:**
   - Edit `C:\Program Files\ADPEN\config.psd1` for your environment (`SmtpServer`, sender/contact/report addresses, thresholds).
   - Optionally replace `Templates\logo.png` with your organization's PNG banner (`600px` wide; must be a regular file, not a symlink).
4. **Verify Offline with `-WhatIf`:**
   `-WhatIf` evaluates Active Directory queries, policy windows, and circuit breakers completely offline without opening any SMTP connection:
   ```powershell
   .\adpen.ps1 -WhatIf
   .\adpen.ps1 -TestSamAccountName 'jexample' -TestRecipientAddress 'jexample@example.com' -WhatIf
   ```
5. **Send a Live Single-User Test:**
   Keep `TestMode = $true` (or pass `-TestSamAccountName` and `-TestRecipientAddress`), run `.\adpen.ps1`, and confirm delivery and formatting. Once verified, set `TestMode = $false` in `config.psd1`.
6. **Sign `adpen.ps1` for `AllSigned` Execution:**
   Sign `adpen.ps1` with your enterprise code-signing certificate (see [about_Signing](https://learn.microsoft.com/powershell/module/microsoft.powershell.core/about/about_signing)):
   ```powershell
   $cert = Get-ChildItem -Path Cert:\CurrentUser\My -CodeSigningCert | Select-Object -First 1
   Set-AuthenticodeSignature -FilePath 'C:\Program Files\ADPEN\adpen.ps1' -Certificate $cert
   ```
7. **Register the Scheduled Task under a Read-Only gMSA:**
   ```powershell
   $action = New-ScheduledTaskAction `
       -Execute 'C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe' `
       -Argument '-NoLogo -NoProfile -NonInteractive -ExecutionPolicy AllSigned -File "C:\Program Files\ADPEN\adpen.ps1"' `
       -WorkingDirectory 'C:\Program Files\ADPEN'

   $trigger = New-ScheduledTaskTrigger -Daily -At '08:00AM'

   $principal = New-ScheduledTaskPrincipal `
       -UserId 'EXAMPLE\svc-adpen$' `
       -LogonType Password `
       -RunLevel LeastPrivilege

   Register-ScheduledTask `
       -TaskName 'ADPEN Password Expiry Notifier' `
       -Action $action `
       -Trigger $trigger `
       -Principal $principal `
       -Description 'Sends daily Active Directory password expiry notifications.'
   ```

---

## Command-Line Parameters

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-ConfigPath` | `string` | `$PSScriptRoot\config.psd1` | Path to the `.psd1` configuration file. |
| `-TestSamAccountName` | `string` | *(none)* | Scopes the AD LDAP filter to `(sAMAccountName=<escaped>)` for single-account testing. |
| `-TestRecipientAddress` | `string` | *(none)* | Redirects outbound user and report emails to the specified test address. |
| `-WhatIf` | `switch` | `$false` | Simulates candidate matching and mail generation without opening any SMTP connection. |
| `-Confirm` | `switch` | `$false` | Prompts for confirmation before sending each email. |

---

## Configuration Reference (`config.psd1`)

| Key | Default in `config.example.psd1` | Description |
|---|---|---|
| `PwdNotificationStartInDays` | `15` | Days prior to password expiration to begin notifying users (`>= 0`). |
| `MaxExpiredDaysToNotify` | `7` | Maximum days *after* expiration to continue notifying users (`0` disables post-expiry user emails while still warning pre-expiry). |
| `MaxNotificationsPerRun` | `250` | Safety circuit breaker: aborts the run before sending any mail if matched candidates exceed this count. |
| `ReportsEnabled` | `$true` | Enables daily Helpdesk summary report when at least one user is expired or expiring within 24 hours. |
| `SearchBase` | `''` | Optional OU Distinguished Name (e.g., `'OU=Users,DC=example,DC=com'`) to scope user discovery. |
| `SmtpServer` | `'mailserver.example.com'` | FQDN of the outbound SMTP server. |
| `SmtpPort` | `587` | TCP port for SMTP submission (`587` recommended for STARTTLS). |
| `SmtpEnableSsl` | `$true` | Enables STARTTLS / TLS encryption on the SMTP connection. |
| `SmtpUseDefaultCredentials` | `$false` | Uses the process identity's Kerberos/Windows credentials (set `$true` for authenticated gMSA internal relays). |
| `EmailContactAddress` | `'support@example.com'` | Support email address linked in user notifications. |
| `EmailContactDisplayName` | `'IS Support'` | Display text for the support link in user notifications. |
| `EmailContactSubject` | `'Password Assistance Request'` | Pre-populated `mailto:` subject line (URI-encoded automatically). |
| `EmailReportAddress` | `'helpdesk@example.com'` | Recipient email address for the administrator summary report. |
| `EmailReportDisplayName` | `'IS Helpdesk'` | Display name for the administrator summary report recipient. |
| `EmailReportSubjectPrefix` | `'Report of expired/expiring users for'` | Subject prefix for the summary report (`YYYY-MM-DD` is appended). |
| `EmailFromAddress` | `'no-reply@example.com'` | `From` header address for outbound emails. |
| `EmailFromDisplayName` | `'Automated Password Expiry Notifier'` | `From` display name and footer bot attribution. |
| `EmailExempt` | `@()` | Array of `sAMAccountName` strings exempt from notifications (case-insensitive). |
| `TestMode` | `$true` | Scopes AD queries to `TestSamAccountName` or `TestDisplayName` and redirects user emails to `TestAddress`. |
| `TestAddress` | `'jexample@example.com'` | Recipient address used when `TestMode = $true`. |
| `TestSamAccountName` | `''` | Preferred exact `sAMAccountName` filter when `TestMode = $true`. |
| `TestDisplayName` | `'John Example'` | Fallback exact `displayName` filter when `TestMode = $true` and `TestSamAccountName` is empty. |

---

## References

1. [Brice Lambson — Simple Template Engine for PowerShell](https://www.bricelam.net/2012/09/simple-template-engine-for-powershell.html)
2. [MailChimp Email Blueprints](https://github.com/mailchimp/email-blueprints) (`base_boxed_basic_query.html`, adapted for `Templates/notificationEmail.html` and `Templates/reportEmail.html`)
3. [Microsoft PowerShell — about_Signing](https://learn.microsoft.com/powershell/module/microsoft.powershell.core/about/about_signing)
