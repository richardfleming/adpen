# Changelog

All notable changes to **Active Directory Password Expiry Notifier (`ADPEN`)** are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

---

## [2.0.0-alpha.1] - 2026-12-29 (Alpha Pre-Release -- Unverified in Live AD)

> **Pre-Release Notice:** `v1.1.0` remains the latest stable release. `v2.0.0-alpha.1` has been verified against `PSScriptAnalyzer` and automated Pester unit and loopback integration suites on Windows PowerShell `5.1` and PowerShell `7+`, but has not yet been validated against a live Active Directory Domain Controller or Exchange Online tenant.

### Breaking Changes & Migration from `v1.1.0`
- **Multi-Edition PowerShell Module Layout:** Replaced root `adpen.ps1`, root `config.example.psd1`, and root `Templates/` with an installable PowerShell module (`src/ADPEN/ADPEN.psd1`, compatible with both Windows PowerShell `5.1` Desktop and PowerShell `7+` Core) and externalized template/config assets under `config/`. Users who require the standalone single-script architecture can continue pinning tag [`v1.1.0`](https://github.com/richardfleming/adpen/releases/tag/v1.1.0).
- **Nested Configuration Schema:** Reorganized flat `.psd1` keys into validated sections (`Directory`, `Schedule`, `Transport`, `Templates`, `Telemetry`, `Testing`) in `config/config.example.psd1`.
- **Microsoft Graph Default Transport:** Changed default outbound provider from `.NET SmtpClient` to `Transport.Provider = 'Graph'` (`POST /v1.0/users/{id}/sendMail`) in preparation for Exchange Online disabling SMTP AUTH Basic Authentication by default at the end of January 2027. Existing internal-relay deployments can set `Transport.Provider = 'SmtpLegacy'`.
- **Anti-Phishing & Privacy Defaults:** Changed default user remediation instructions to `LinkFreeInstructions` (zero clickable hyperlinks) and defaulted `Telemetry.SendSummaryEmail = $false` in favour of structured Windows Event Log / JSONL telemetry.

### Added
- **Five Exported Cmdlets:** `Get-ADExpiringUser`, `Invoke-ADPasswordExpiryNotifier`, `Test-ADPENConfiguration`, `Register-ADPENScheduledTask`, and `Install-ADPENMailKit`.
- **Multi-Domain & Forest Discovery:** Added `Directory.Scope` (`CurrentDomain`, `Forest`, `Explicit`) to iterate per-domain Domain Controllers directly while blocking Global Catalog ports (`3268`/`3269`), alongside `msDS-ResultantPSO` policy reporting.
- **Atomic Milestone Ledger & Concurrency Lock:** Added `ledger.json` (`ObjectGUID + pwdLastSet` composite key, UTF-8 without BOM temp-file + atomic `Move-Item`, automatic reset on password change, configurable retention pruning) and `Global\ADPEN_ExecutionLock` OS mutex protection.
- **Dual Safety Circuit Breakers:** Added `Schedule.MaxDomainPercentage` (`15.0%` default anomaly guard with `-Force` override) alongside `Schedule.MaxNotificationsPerRun` (`250`).
- **Zero-Dependency RS256 JWT & HTTP `429` Backoff:** Built native `.NET` RSA-SHA256 client-assertion JWT generation (`New-GraphClientAssertionJwt`) and `HttpClient` retry handling honouring `Retry-After` delta-seconds and HTTP-date headers.
- **Optional MailKit Transport & SHA-256 Installer:** Added `Install-ADPENMailKit` with pinned NuGet SHA-256 package verification for `net48` and `net8.0` without committing binary `.dll` files to Git.
- **Responsive HTML5 Dark Mode Templates & S/MIME Signing:** Replaced 2012 XHTML 1.0 templates with clean HTML5 + `prefers-color-scheme: dark` templates and optional PKCS#7 (`SignedCms`) S/MIME digital signing (`Templates.SmimeSign`).
- **Automated CI Matrix:** Added Pester v5 unit and loopback integration test suites plus `.github/workflows/ci.yml` testing both `pwsh` (7+) and `powershell` (5.1) on `windows-latest`.

---

## [1.1.0] - 2026-12-29

### Changed
- Externalized site configuration from inline script variables to `config.example.psd1` (`Import-PowerShellDataFile`) to preserve Authenticode signatures under `AllSigned`.
- Replaced raw `[ADSI]"LDAP://..."` domain `MaxPwdAge` math with Domain Controller-computed `msDS-UserPasswordExpiryTimeComputed` over Kerberos-signed/sealed ADWS (`Issues #2`–`#4`).
- Added `[CmdletBinding(SupportsShouldProcess)]` offline `-WhatIf` support, `$PSScriptRoot` path resolution (`Issue #1`), `ReparsePoint` symlink rejection, RFC 4515 LDAP filter escaping, HTML/URI encoding, STARTTLS port `587` defaults, `text/plain` + `text/html` `AlternateView`s, and `MaxNotificationsPerRun` circuit breaker.
