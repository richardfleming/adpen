# Active Directory Password Expiry Notifier (ADPEN) v2.0.0-alpha.1

> [!WARNING]
> **Alpha Pre-Release Status (`v2.0.0-alpha.1`):**
> - **Recommended Production Release:** **[`v1.1.0` (Latest Stable Release)](https://github.com/richardfleming/adpen/releases/latest)** remains the recommended stable release (hardened standalone `adpen.ps1`).
> - **`v2.0.0-alpha.1` (`master`) is an alpha pre-release:** Although verified by `PSScriptAnalyzer` and `32/32` automated unit and loopback integration tests on both Windows PowerShell `5.1` and PowerShell `7+`, **it has not yet been field-tested against a live Active Directory Domain Controller or Exchange Online tenant**. Always validate thoroughly in a non-production lab using `Test-ADPENConfiguration`, `Get-ADExpiringUser`, and `Invoke-ADPasswordExpiryNotifier -WhatIf` before any production rollout.

`ADPEN` (`v2.0.0-alpha.1`) is an Authenticode-signable, multi-edition PowerShell module (`Windows PowerShell 5.1` Desktop and `PowerShell 7+` Core) for enterprise Active Directory and Hybrid Microsoft Entra ID environments. It evaluates Domain Controller-constructed `msDS-UserPasswordExpiryTimeComputed` attributes over Kerberos-signed/sealed ADWS (`TCP 9389`), honours Fine-Grained Password Policies (`msDS-ResultantPSO`) and `[MS-ADTS]` §3.1.1.4.5.33 sentinel rules, tracks milestone notifications idempotently in an atomic JSON ledger, and delivers notifications via **Microsoft Graph (`sendMail`)**, **MailKit**, or internal Kerberos SMTP relays. See [CHANGELOG.md](CHANGELOG.md) for `v1.1.0` to `v2.0.0-alpha.1` migration details.

---

> [!IMPORTANT]
> **Policy Guidance (NIST SP 800-63B-4 & Microsoft Security Baselines):**
> Modern identity standards—including **NIST SP 800-63B-4** (Final, July 2025, §3.1.1.2, which mandates that verifiers *SHALL NOT* require periodic rotation of uncompromised passwords) and **Microsoft Windows Security Baselines**—favour phishing-resistant MFA, banned-password protection, and breach-driven resets over arbitrary password aging. `ADPEN v2.0` is engineered as an operational lockout-prevention control for organizations bound by external regulatory or contractual mandates, targeted Fine-Grained Password Policies, or phased cloud transitions where `MaximumPasswordAge` remains enforced. See [docs/hybrid-entra-and-nist.md](docs/hybrid-entra-and-nist.md).

---

## Key Capabilities in `v2.0.0`

- **Multi-Edition PowerShell Module (`5.1` + `7+`):** Composable, testable cmdlets (`Get-ADExpiringUser`, `Invoke-ADPasswordExpiryNotifier`, `Test-ADPENConfiguration`, `Register-ADPENScheduledTask`, `Install-ADPENMailKit`) with strict separation between immutable signed module code (`C:\Program Files\WindowsPowerShell\Modules\ADPEN`) and mutable configuration/state (`C:\ProgramData\ADPEN`).
- **January 2027 Exchange Online Ready (`Graph` Default Transport):** Zero-dependency RS256 X.509 client-assertion JWT signing against Microsoft Graph `POST /v1.0/users/{id}/sendMail`, paired with **Exchange Online RBAC for Applications** (`Application Mail.Send` scoped to a single sender mailbox) and automatic HTTP `429` `Retry-After` backoff. Also supports SHA-256-verified **MailKit** (`StartTls` / `XOAUTH2`) and pooled **`.NET SmtpClient`** for air-gapped relays.
- **Milestone Cadence & Atomic Idempotency Ledger:** Sends targeted reminders at discrete milestones (`14, 7, 3, 1` days plus `< 24h` expiry day) keyed by immutable `ObjectGUID + pwdLastSet` in `ledger.json`, guarded by a named OS mutex (`Global\ADPEN_ExecutionLock`). Safe to run hourly or retry after host reboots without duplicate emails; resets automatically as soon as a user updates their password.
- **gMSA-Native Zero-Secret Operations:** Designed to run on a dedicated Tier-1/Tier-2 member server under a read-only Group Managed Service Account (`EXAMPLE\svc-adpen$`) using machine-store certificates (`Cert:\LocalMachine\My\<Thumbprint>`)—never on a Domain Controller and without user-profile DPAPI dependencies.
- **Anti-Phishing Defaults & Optional S/MIME Signing:** Defaults to `LinkFreeInstructions` (zero clickable hyperlinks in password notices) with modern responsive HTML5 + Dark Mode templates and optional cryptographic PKCS#7 **S/MIME signing**.
- **Structured SIEM Observability:** Emits structured run and per-user telemetry to **Windows Event Log** and/or **JSONL** (`audit.jsonl`) by default, keeping cleartext Helpdesk roster emails disabled unless explicitly enabled.

---

## Quick Start

1. **Install Prerequisites on a Dedicated Member Server (Never a Domain Controller):**
   ```powershell
   Install-WindowsFeature -Name RSAT-AD-PowerShell
   ```
2. **Stage the Module & Site Configuration:**
   ```powershell
   # Copy module to system module path
   $modDest = 'C:\Program Files\WindowsPowerShell\Modules\ADPEN\2.0.0'
   New-Item -ItemType Directory -Path $modDest -Force | Out-Null
   Copy-Item -Path '.\src\ADPEN\*' -Destination $modDest -Recurse -Force

   # Stage mutable configuration and templates under ProgramData
   New-Item -ItemType Directory -Path 'C:\ProgramData\ADPEN\templates' -Force | Out-Null
   Copy-Item -LiteralPath '.\config\config.example.psd1' -Destination 'C:\ProgramData\ADPEN\config.psd1'
   Copy-Item -Path '.\config\templates\*' -Destination 'C:\ProgramData\ADPEN\templates' -Force
   ```
3. **Configure Transport & Validate Pre-Flight Readiness:**
   Edit `C:\ProgramData\ADPEN\config.psd1` (setting `Templates.TemplateDirectory = 'C:\ProgramData\ADPEN\templates'` and your `Transport` settings), then run:
   ```powershell
   Import-Module ADPEN
   Test-ADPENConfiguration -ConfigPath 'C:\ProgramData\ADPEN\config.psd1' -ThrowOnFailure
   ```
4. **Audit Expiring Accounts Interactively (Read-Only):**
   ```powershell
   Get-ADExpiringUser -ConfigPath 'C:\ProgramData\ADPEN\config.psd1' |
       Format-Table Domain, SamAccountName, Status, DaysRemaining, ExpiresUtc, ResultantPSO
   ```
5. **Perform a Dry Run (`-WhatIf`), Sign Module Files & Register the gMSA Scheduled Task:**
   ```powershell
   Invoke-ADPasswordExpiryNotifier -ConfigPath 'C:\ProgramData\ADPEN\config.psd1' -WhatIf

   Register-ADPENScheduledTask `
       -ServiceAccount 'EXAMPLE\svc-adpen$' `
       -ConfigPath 'C:\ProgramData\ADPEN\config.psd1'
   ```

---

## Exported Cmdlets

| Cmdlet | Purpose |
|---|---|
| `Get-ADExpiringUser` | Read-only Active Directory discovery cmdlet returning `ADPEN.ExpiringUser` objects across the current domain, explicit domain FQDNs, or an entire AD forest. |
| `Invoke-ADPasswordExpiryNotifier` | Primary orchestrator supporting `-WhatIf` / `-Confirm`, named mutex locking, atomic `ledger.json` milestone tracking, count & domain-percentage (`15%`) circuit breakers, and multi-provider delivery. |
| `Test-ADPENConfiguration` | Pre-flight validator inspecting `.psd1` schema rules, symlink/reparse-point safety, ledger directory readiness, X.509 private-key access, and AD domain resolution. |
| `Register-ADPENScheduledTask` | Registers `\ADPEN\DailyPasswordExpiryCheck` under `EXAMPLE\svc-adpen$` (`-LogonType Password -RunLevel LeastPrivilege`) with `-ExecutionPolicy AllSigned` and zero `.bat` wrappers. |
| `Install-ADPENMailKit` | Optional helper that downloads NuGet `MailKit`/`MimeKit` archives over HTTPS and verifies pinned SHA-256 digests before extracting `net48` and `net8.0` assemblies. |

---

## Architecture & Operations Guides

- **[Member-Server & gMSA Deployment Guide](docs/deployment-gmsa.md):** Step-by-step setup for `EXAMPLE\svc-adpen$`, directory ACL hardening, X.509 private-key permissions, Event Log source registration, and Authenticode code signing.
- **[Exchange Online RBAC for Applications Guide](docs/exchange-online-rbac.md):** Least-privilege `Application Mail.Send` (and `Application SMTP.SendAsApp`) scoping to `noreply-adpen@example.com` ahead of Exchange Online's January 2027 SMTP Basic Auth retirement.
- **[Hybrid Microsoft Entra ID & NIST SP 800-63B-4 Guide](docs/hybrid-entra-and-nist.md):** Password Hash Synchronization caveats (`CloudPasswordPolicyForPasswordSyncedUsersEnabled`), Self-Service Password Reset (SSPR) Writeback, anti-phishing link-free vs. writeback modes, and S/MIME configuration.

---

## Local Development & Verification

```powershell
Invoke-ScriptAnalyzer -Path ./src -Recurse -Settings ./tests/PSScriptAnalyzerSettings.psd1
Invoke-Pester -Path ./tests
```

## Licence

Released under the [MIT Licence](LICENSE).
