# Hybrid Microsoft Entra ID, Anti-Phishing Posture & NIST SP 800-63B-4

## 1. Policy Context: NIST SP 800-63B-4 & Microsoft Security Baselines

Before deploying automated password expiration reminders, review whether periodic password rotation is still warranted in your environment:

- **NIST SP 800-63B-4 (Final, July 2025, §3.1.1.2):** Upgraded its password expiration guidance from *SHOULD NOT* (Revision 3) to a mandatory **`SHALL NOT`**:
  > *"Verifiers and CSPs SHALL NOT require subscribers to change passwords periodically. However, verifiers SHALL force a change if there is evidence that the authenticator has been compromised."*
- **Microsoft Windows & M365 Security Baselines:** Removed `MaximumPasswordAge` from recommended baselines (starting with Windows 10 v1903 / Windows Server v1903), recommending longer passphrases (>= 14 characters), phishing-resistant MFA (FIDO2 / Windows Hello for Business), Microsoft Entra Password Protection (custom banned password lists), and continuous identity risk detection.

**Where `ADPEN v2.0.0` Fits:** Many organizations remain subject to external regulatory frameworks, legacy cyber-insurance or defence contracts, phased cloud migrations, or targeted Fine-Grained Password Policies (`msDS-ResultantPSO`) where `maxPwdAge` is still enforced. In remote and hybrid workplaces—where laptops rarely execute interactive domain controller logons that display native Windows expiry prompts—unannounced password expiration causes disruptive VPN, RADIUS, SMB, and SaaS lockouts. `ADPEN v2.0.0` prevents those silent lockouts safely while minimizing inbox fatigue through milestone cadence (`14, 7, 3, 1` days).

---

## 2. Hybrid Microsoft Entra ID Mechanics & Caveats

### 2.1 Password Hash Synchronization (`CloudPasswordPolicyForPasswordSyncedUsersEnabled`)

By default, when Microsoft Entra Connect Sync synchronizes password hashes from on-premises Active Directory to Microsoft Entra ID, it stamps `DisablePasswordExpiration` on each cloud user's `PasswordPolicies` attribute. Consequently:

1. **Default Hybrid Behaviour:** An expired on-premises Active Directory password blocks on-premises Kerberos/NTLM/LDAP/RADIUS authentication, while **cloud Entra ID sign-ins continue to accept the old password** unless `CloudPasswordPolicyForPasswordSyncedUsersEnabled` is enabled via Microsoft Graph (`Update-MgDirectoryOnPremiseSynchronization`).
2. **Retroactive Behaviour Caveat:** Enabling `CloudPasswordPolicyForPasswordSyncedUsersEnabled` does **not** clear `DisablePasswordExpiration` from already-synced users until their *next* on-premises password change (unless cleared explicitly via `Update-MgUser -PasswordPolicies None`).
3. **Active Token Persistence:** Even when cloud password expiration is enforced, Entra ID does not interrupt users holding a valid Primary Refresh Token (PRT), refresh token, or active SSO browser session—expiration prompts appear only during interactive password entry.
4. **Synchronized Service Accounts:** If you enable `CloudPasswordPolicyForPasswordSyncedUsersEnabled`, ensure non-human service accounts synced to Entra ID explicitly retain `DisablePasswordExpiration` (`Update-MgUser -PasswordPolicies DisablePasswordExpiration`).

### 2.2 Self-Service Password Reset (SSPR) & Password Writeback

Both **Microsoft Entra Connect Sync** and **Microsoft Entra Cloud Sync** support **SSPR Password Writeback** (requiring Microsoft Entra ID P1 or P2 licensing):

- **Proactive Password Change** *(user knows their current unexpired password)*: `https://mysignins.microsoft.com/security-info/password/change` writes the new password synchronously back to on-premises Active Directory without requiring corporate VPN connectivity.
- **Self-Service Password Reset** *(forgotten or already-expired password)*: `https://aka.ms/sspr` (`passwordreset.microsoftonline.com`) verifies registered authentication methods and resets the on-premises AD password.
  - *Minimum Password Age (`minPwdAge`) Note:* If your on-premises AD Default Domain Policy or PSO sets `MinimumPasswordAge` > `0` days, rapid back-to-back user password changes can be rejected by the Domain Controller during writeback unless accounted for in helpdesk procedures.

---

## 3. Choosing a Remediation Mode & Anti-Phishing Posture

Security awareness programmes rightly train employees **never** to click "Reset Your Password" links inside unexpected emails. Sending unverified internal IT emails containing clickable password links undermines that training and creates lookalike pretexting opportunities for attackers.

`ADPEN v2.0.0` provides three configurable modes under `Templates.RemediationMode`:

| Mode | Hyperlinks in Email | Recommended When |
|---|---|---|
| **`LinkFreeInstructions`** *(Default)* | **Zero (`0`) clickable links** | Strongest anti-phishing posture. Instructs users to press `Ctrl+Alt+Delete` on their workstation or open their browser manually to their bookmarked corporate portal (`PortalDisplayText`). |
| **`EntraPasswordWriteback`** | Verified `https://` links only (`PortalUrl`, `SsprUrl`, optional `SupportEmail`) | Remote-first workforce with Entra Password Writeback enabled, ideally paired with **S/MIME digital signing (`SmimeSign = $true`)**. |
| **`OnPremCtrlAltDel`** | **Zero (`0`) clickable links** | Purely on-premises Active Directory environments without a web password portal. |

---

## 4. Strengthening Authenticity with S/MIME Digital Signing

When `Templates.SmimeSign = $true`, `ADPEN` wraps the entire `multipart/alternative` + inline logo MIME structure inside a cryptographic **PKCS#7 (`application/pkcs7-mime; smime-type=signed-data`)** envelope signed with SHA-256 using an enterprise S/MIME certificate (`Templates.SmimeCertificateThumbprint`) issued to `noreply-adpen@example.com`.

Outlook, Apple Mail, and iOS Mail validate the certificate chain against your enterprise Root/Issuing CA and display a trusted digital-signature ribbon—giving employees a clear, non-spoofable visual indicator that distinguishes genuine `ADPEN` notices from external phishing attempts.
