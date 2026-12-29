# Exchange Online Least-Privilege Setup (`RBAC for Applications`)

## 1. Context: January 2027 Exchange Online SMTP Basic Auth Deprecation

Microsoft Exchange Online disables **SMTP AUTH Basic Authentication** by default at the **end of January 2027** (with permanent platform removal scheduled for the second half of 2027), and `.NET`'s `System.Net.Mail.SmtpClient` (`DE0005`) and PowerShell's `Send-MailMessage` are officially obsolete.

`ADPEN v2.0.0` defaults to **`Transport.Provider = 'Graph'`** (`POST https://graph.microsoft.com/v1.0/users/{sender}/sendMail`) authenticated with an X.509 client certificate—requiring **zero third-party PowerShell modules or NuGet binaries**.

---

## 2. Critical Security Rule: Never Grant Unscoped Entra `Mail.Send`

> [!CAUTION]
> Granting the Microsoft Graph **Application** permission `Mail.Send` directly in Microsoft Entra ID (with tenant admin consent) permits that application credential to send email **as any mailbox in the entire organization, including executives and board members**.
>
> Likewise, do **not** use `New-ApplicationAccessPolicy`—Microsoft has officially deprecated `ApplicationAccessPolicy` in favour of **Role Based Access Control (RBAC) for Applications** in Exchange Online.

Because Microsoft Entra ID and Exchange Online RBAC permissions are **additive**, you must:
1. **Leave `Mail.Send` unconsented (or absent) in Microsoft Entra ID**, and
2. Grant **`Application Mail.Send`** inside **Exchange Online RBAC for Applications**, scoped exclusively to your dedicated notification mailbox (`noreply-adpen@example.com`).

---

## 3. Step-by-Step Configuration

### Step 1 — Create Dedicated Notification Mailbox (or Shared Mailbox)

Create a dedicated shared or licensed mailbox in Exchange Online (for example, `noreply-adpen@example.com`) and configure your domain's SPF/DKIM/DMARC alignment.

### Step 2 — Register the Application in Microsoft Entra ID & Upload Public Certificate

1. In the **Microsoft Entra admin centre** (`App registrations`), register a new single-tenant application named `ADPEN-PasswordNotifier`.
2. Record the **Application (client) ID** and **Directory (tenant) ID**.
3. Under **Certificates & secrets -> Certificates**, upload ONLY the public `.cer` file corresponding to the certificate stored in `Cert:\LocalMachine\My` on your `ADPEN` management server.
4. Under **API permissions**, do **not** grant admin consent to Graph `Mail.Send`. (No Entra API permissions beyond the default placeholder are required when using Exchange Online RBAC for Applications.)
5. Locate the corresponding **Enterprise Application (Service Principal)** in Microsoft Entra ID (`Enterprise applications -> ADPEN-PasswordNotifier`) and record its **Object ID** (`<EntraServicePrincipalObjectId>`). *(Note: this Object ID differs from the App Registration's Object ID!)*

### Step 3 — Scope `Application Mail.Send` in Exchange Online PowerShell

Connect to Exchange Online PowerShell (`ExchangeOnlineManagement` v3.x) as an Exchange Administrator:

```powershell
Connect-ExchangeOnline

$appId = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee'        # Application (client) ID
$spObjectId = '99999999-8888-7777-6666-555555555555'   # Enterprise Application (Service Principal) Object ID

# 1. Register the Entra Service Principal inside Exchange Online RBAC
New-ServicePrincipal `
    -AppId $appId `
    -ObjectId $spObjectId `
    -DisplayName 'ADPEN-PasswordNotifier'

# 2. Create a Management Scope restricted strictly to noreply-adpen@example.com
New-ManagementScope `
    -Name 'Scope-ADPEN-SenderOnly' `
    -RecipientRestrictionFilter "PrimarySmtpAddress -eq 'noreply-adpen@example.com'"

# 3. Assign 'Application Mail.Send' scoped exclusively to that single mailbox
New-ManagementRoleAssignment `
    -Name 'ADPEN-SendMail-Scoped' `
    -App $appId `
    -Role 'Application Mail.Send' `
    -CustomResourceScope 'Scope-ADPEN-SenderOnly'
```

### Step 4 — Verify Scope Boundaries Immediately

Exchange Online caches service principal authorization metadata for 30 to 120 minutes, but `Test-ServicePrincipalAuthorization` evaluates your RBAC rules immediately:

```powershell
# Must return InScope = True for the dedicated sender mailbox:
Test-ServicePrincipalAuthorization `
    -Identity $appId `
    -Resource 'noreply-adpen@example.com'

# Must return InScope = False for any other user mailbox:
Test-ServicePrincipalAuthorization `
    -Identity $appId `
    -Resource 'ceo@example.com'
```

### Step 5 — Configure `C:\ProgramData\ADPEN\config.psd1`

```powershell
Transport = @{
    Provider        = 'Graph'
    FromAddress     = 'noreply-adpen@example.com'
    FromDisplayName = 'Automated Password Expiry Notifier'

    Graph = @{
        TenantId                 = '11111111-2222-3333-4444-555555555555'
        ClientId                 = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee'
        CertificateThumbprint    = '0123456789ABCDEF0123456789ABCDEF01234567'
        CertificateStoreLocation = 'LocalMachine'
        ClientSecretEnvVar       = ''
        AuthorityHost            = 'https://login.microsoftonline.com'
        GraphEndpoint            = 'https://graph.microsoft.com'
    }
}
```

---

## 4. Alternative: Scoped `MailKit` SMTP OAuth2 (`XOAUTH2`)

If your architecture requires SMTP submission (`smtp.office365.com:587`) rather than Graph HTTPS, assign the **`Application SMTP.SendAsApp`** role instead of `Application Mail.Send` against the same `Scope-ADPEN-SenderOnly` management scope, run `Install-ADPENMailKit`, and configure `Transport.Provider = 'MailKit'` with `AuthMode = 'OAuth2'`.
