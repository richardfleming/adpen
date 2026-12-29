# Member-Server & gMSA Deployment Guide (`ADPEN v2.0.0`)

## 1. Tier-0 Architecture Rule: Never Run on a Domain Controller

Active Directory password expiration attributes (`pwdLastSet`, `userAccountControl`, `mail`, `msDS-UserPasswordExpiryTimeComputed`, and `msDS-ResultantPSO`) require only read-only directory access. **Never deploy or schedule `ADPEN` on a Tier-0 Domain Controller.**

Deploy `ADPEN` on a dedicated Tier-1 or Tier-2 Windows Server 2019, 2022, or 2025 management host with the `RSAT-AD-PowerShell` feature installed:

```powershell
Install-WindowsFeature -Name RSAT-AD-PowerShell
```

On Windows Server 2019, 2022, and 2025, `RSAT-AD-PowerShell` loads natively in **both** Windows PowerShell `5.1` (`Desktop`) and PowerShell `7+` (`Core`).

---

## 2. Provisioning the Group Managed Service Account (`EXAMPLE\svc-adpen$`)

Group Managed Service Accounts (gMSAs) rotate their 120-character Active Directory passwords automatically and cannot be used for interactive logons.

1. **Ensure a KDS Root Key Exists in the Forest** *(run once per forest by a Domain/Enterprise Admin; allow 10 hours for replication across all Domain Controllers before creating your first gMSA)*:
   ```powershell
   Get-KdsRootKey
   # If empty in production: Add-KdsRootKey -EffectiveTime ((Get-Date).AddHours(-10)) # lab only; omit -EffectiveTime in prod
   ```

2. **Create a Host Security Group & the gMSA:**
   ```powershell
   New-ADGroup -Name 'SG-ADPEN-Hosts' -GroupScope Global -GroupCategory Security
   Add-ADGroupMember -Identity 'SG-ADPEN-Hosts' -Members 'MGMT01$'
   # Reboot MGMT01 (or purge machine Kerberos tickets) so MGMT01$ picks up SG-ADPEN-Hosts membership.

   New-ADServiceAccount `
       -Name 'svc-adpen' `
       -DNSHostName 'svc-adpen.corp.example.com' `
       -PrincipalsAllowedToRetrieveManagedPassword 'SG-ADPEN-Hosts' `
       -RestrictToOutboundAuthenticationOnly
   ```

3. **Install & Test the gMSA on the Member Server (`MGMT01`):**
   ```powershell
   Install-ADServiceAccount -Identity 'svc-adpen'
   Test-ADServiceAccount -Identity 'svc-adpen' # Must return True
   ```

4. **Active Directory Read Permissions:**
   - Standard `Authenticated Users` permissions allow reading `msDS-UserPasswordExpiryTimeComputed`, `pwdLastSet`, `mail`, and `displayName` in default AD DS environments.
   - In hardened directories where default read ACEs have been removed (or if reporting Fine-Grained Password Policy names via `msDS-ResultantPSO`), grant **Read-Only** permissions on target user OUs and `CN=Password Settings Container,CN=System,DC=corp,DC=example,DC=com` to `EXAMPLE\svc-adpen$`. Grant **zero** write permissions and **zero** privileged group memberships.

5. **Grant Batch Logon Right (`SeBatchLogonRight`):**
   Via Group Policy (`Computer Configuration -> Windows Settings -> Security Settings -> Local Policies -> User Rights Assignment -> Log on as a batch job`), add `EXAMPLE\svc-adpen$` on `MGMT01`.

---

## 3. Directory Layout & NTFS ACL Hardening

Separate **immutable signed code** from **mutable configuration and runtime state**:

```powershell
# 1. Immutable signed module directory (Writable ONLY by SYSTEM and Administrators)
$moduleDir = 'C:\Program Files\WindowsPowerShell\Modules\ADPEN\2.0.0'
New-Item -ItemType Directory -Path $moduleDir -Force | Out-Null
Copy-Item -Path '.\src\ADPEN\*' -Destination $moduleDir -Recurse -Force

# 2. Mutable data root under ProgramData
$dataRoot = 'C:\ProgramData\ADPEN'
foreach ($sub in @('templates', 'state', 'logs', 'lib')) {
    New-Item -ItemType Directory -Path (Join-Path $dataRoot $sub) -Force | Out-Null
}
Copy-Item -LiteralPath '.\config\config.example.psd1' -Destination "$dataRoot\config.psd1"
Copy-Item -Path '.\config\templates\*' -Destination "$dataRoot\templates" -Force
```

Lock NTFS permissions so `EXAMPLE\svc-adpen$` has **Read-Only** access to `config.psd1`, `templates\`, and `lib\`, and **Modify** access *only* to `state\` (`ledger.json`) and `logs\` (`audit.jsonl`):

```powershell
# Base ProgramData\ADPEN: Administrators + SYSTEM FullControl; svc-adpen$ ReadAndExecute
icacls 'C:\ProgramData\ADPEN' /inheritance:r `
    /grant:r 'NT AUTHORITY\SYSTEM:(OI)(CI)F' `
    /grant:r 'BUILTIN\Administrators:(OI)(CI)F' `
    /grant:r 'EXAMPLE\svc-adpen$:(OI)(CI)RX'

# Grant Modify on state\ and logs\ only
icacls 'C:\ProgramData\ADPEN\state' /grant 'EXAMPLE\svc-adpen$:(OI)(CI)M'
icacls 'C:\ProgramData\ADPEN\logs'  /grant 'EXAMPLE\svc-adpen$:(OI)(CI)M'
```

---

## 4. Machine-Store X.509 Certificate ACLs (Zero Stored Secrets)

Because gMSAs lack an interactive user profile (making user-scoped DPAPI `Export-Clixml` and Microsoft's archived `SecretStore` unsuitable), `ADPEN v2.0.0` authenticates to Microsoft Graph (and signs optional S/MIME messages) using X.509 certificates in **`Cert:\LocalMachine\My`**.

Import the certificate into `LocalMachine\My` (non-exportable in production) and grant **Read** access on the private key strictly to `EXAMPLE\svc-adpen$`:

```powershell
$thumbprint = '0123456789ABCDEF0123456789ABCDEF01234567'
$cert = Get-Item -LiteralPath "Cert:\LocalMachine\My\$thumbprint"
$rsaKey = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
try {
    $uniqueKeyName = $rsaKey.Key.UniqueName
} finally {
    if ($null -ne $rsaKey) { $rsaKey.Dispose() }
}
$keyPath = Join-Path -Path "$env:ProgramData\Microsoft\Crypto\Keys" -ChildPath $uniqueKeyName

icacls $keyPath /grant 'EXAMPLE\svc-adpen$:R'
```

---

## 5. Registering the Windows Event Log Source & Authenticode Signing

1. **Register the `ADPEN` Event Log Source** *(run once from an elevated Administrator shell on `MGMT01`)*:
   ```powershell
   if (-not [System.Diagnostics.EventLog]::SourceExists('ADPEN')) {
       New-EventLog -LogName 'Application' -Source 'ADPEN'
   }
   ```

2. **Sign All Module Files for `-ExecutionPolicy AllSigned`:**
   ```powershell
   $codeSignCert = Get-ChildItem -Path Cert:\CurrentUser\My -CodeSigningCert | Select-Object -First 1
   Get-ChildItem -Path 'C:\Program Files\WindowsPowerShell\Modules\ADPEN\2.0.0' -Include '*.ps1', '*.psm1', '*.psd1' -Recurse |
       ForEach-Object {
           Set-AuthenticodeSignature -FilePath $_.FullName -Certificate $codeSignCert -HashAlgorithm SHA256
       }
   ```
   Because `C:\ProgramData\ADPEN\config.psd1` is loaded via `Import-PowerShellDataFile`, editing thresholds, exempt accounts, or templates **never** invalidates your Authenticode signatures.

3. **Register the Scheduled Task via PowerShell:**
   > **Warning:** Do not open and re-save a gMSA Scheduled Task inside the `taskschd.msc` GUI, which prompts for a password and can corrupt `-LogonType Password` gMSA bindings. Always manage the task via `Register-ADPENScheduledTask`.

   ```powershell
   Import-Module ADPEN
   Test-ADPENConfiguration -ConfigPath 'C:\ProgramData\ADPEN\config.psd1' -ThrowOnFailure

   Register-ADPENScheduledTask `
       -ServiceAccount 'EXAMPLE\svc-adpen$' `
       -ConfigPath 'C:\ProgramData\ADPEN\config.psd1' `
       -DailyAt ([datetime]::Today.AddHours(8)) `
       -ShellExecutable 'powershell.exe'
   ```
