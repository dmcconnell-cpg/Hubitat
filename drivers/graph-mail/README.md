# Microsoft Graph mail driver for Hubitat

This folder contains a Hubitat Elevation driver that sends notification email through Microsoft Graph `sendMail`. It is the primary path for Microsoft 365 / Exchange Online.

The driver authenticates with the OAuth2 client-credentials flow (an Entra app registration and a client secret). It does not open an SMTP connection and does not use STARTTLS.

**This driver has not been tested on a real Hubitat hub, and it has not sent mail through a real Microsoft 365 tenant.** See [What was checked](#what-was-checked).

Recommended setup, in order:

1. Register the Entra app and grant `Mail.Send`.
2. Restrict that app to one mailbox with an application access policy.
3. Install the driver on the hub and send a test message.

## 1. Register the Entra app

You need an account that can create app registrations and grant tenant admin consent (Cloud Application Administrator, Application Administrator, or Global Administrator). Exchange steps later need Exchange Administrator or Organization Management.

1. Open the [Microsoft Entra admin center](https://entra.microsoft.com).
2. Go to **Identity > Applications > App registrations > New registration**.
3. Name it something like `Hubitat Graph Mail`.
4. Supported account type: **Accounts in this organizational directory only**.
5. Leave the redirect URI empty. Client credentials does not use one.
6. Register the app.
7. On **Overview**, copy:
   - **Application (client) ID**
   - **Directory (tenant) ID**
8. Open **Certificates & secrets > Client secrets > New client secret**.
9. Copy the secret **Value** immediately. The portal shows it only once. Do not use the Secret ID.
10. Open **API permissions > Add a permission > Microsoft Graph > Application permissions**.
11. Select **Mail.Send** and add it.
12. Select **Grant admin consent** for the tenant. The status must show as granted.

`Mail.Send` as an application permission lets the app send as mailboxes in the tenant without a signed-in user. The next section limits that to one mailbox. Do not add delegated `Mail.Send`. This driver never signs a user in.

Use a dedicated licensed mailbox, for example `hubitat@yourdomain.com`. The mailbox needs an Exchange Online license. Shared mailboxes can work as the sending mailbox when the app is allowed to send as that mailbox; a licensed user mailbox is the simpler choice.

Client secrets expire. When the secret expires, token requests fail until you create a new secret and paste the new value into the driver.

## 2. Restrict the app to one mailbox

An unscoped `Mail.Send` application permission can send as any mailbox in the tenant. Create an application access policy so this app can send only as the Hubitat mailbox.

Application access policies are the restriction Microsoft documented for Graph application permissions. Microsoft now labels them legacy and says new configurations should use [RBAC for Applications](https://learn.microsoft.com/en-us/exchange/permissions-exo/application-rbac). Application access policies still work, and they are the method that matches a `Mail.Send` grant in Entra. If you use RBAC for Applications instead, remove the tenant-wide `Mail.Send` grant from Entra. Exchange combines Entra grants and RBAC grants, so leaving the Entra grant in place cancels the mailbox restriction. The RBAC alternative is at the end of this section.

### Application access policy

Connect to Exchange Online PowerShell:

```powershell
Install-Module ExchangeOnlineManagement
Connect-ExchangeOnline
```

Create a mail-enabled security group whose only member is the sending mailbox, then point the policy at that group. Replace the addresses and the client ID.

```powershell
$mailbox = "hubitat@yourdomain.com"
$appId = "00000000-0000-0000-0000-000000000000"

New-DistributionGroup -Name "Hubitat Graph Mail Senders" -Type Security -Members $mailbox

New-ApplicationAccessPolicy `
    -AppId $appId `
    -PolicyScopeGroupId "Hubitat Graph Mail Senders" `
    -AccessRight RestrictAccess `
    -Description "Hubitat Graph mail driver may send only as the Hubitat mailbox"
```

Confirm the policy allows the sending mailbox and denies another mailbox:

```powershell
Test-ApplicationAccessPolicy -Identity "hubitat@yourdomain.com" -AppId $appId
Test-ApplicationAccessPolicy -Identity "someone.else@yourdomain.com" -AppId $appId
```

The first result should be `Granted`. The second should be `Denied`.

Policy changes can take up to about 30 minutes to apply, and Microsoft documents up to an hour in some cases. `Test-ApplicationAccessPolicy` checks the policy itself and does not wait for that cache.

The policy limits which mailbox the app can use. It does not limit who the message can be sent to.

### RBAC for Applications (current Microsoft replacement)

Use this only if you want the replacement model. After it is in place, remove the Entra `Mail.Send` application permission. Keep admin consent only if some other permission still needs it; for this driver, the Exchange role assignment is what authorizes sending.

```powershell
Connect-ExchangeOnline
Connect-MgGraph -Scopes "Application.Read.All"

$appId = "00000000-0000-0000-0000-000000000000"
$sp = Get-MgServicePrincipal -Filter "appId eq '$appId'"

New-ServicePrincipal -AppId $sp.AppId -ObjectId $sp.Id -DisplayName "Hubitat Graph Mail"
New-ManagementScope -Name "Hubitat sending mailbox" -RecipientRestrictionFilter "PrimarySmtpAddress -eq 'hubitat@yourdomain.com'"
New-ManagementRoleAssignment -App $sp.Id -Role "Application Mail.Send" -CustomResourceScope "Hubitat sending mailbox"

Test-ServicePrincipalAuthorization -Identity $sp.Id -Resource "hubitat@yourdomain.com"
```

Use the enterprise application object ID (`$sp.Id`), not the app registration object ID. Permission changes can take from 30 minutes to 2 hours to reach the mail APIs. `Test-ServicePrincipalAuthorization` bypasses that cache.

## From address and Send As

Graph `POST /users/{mailbox}/sendMail` sends from the mailbox in the URL. That mailbox is the **Sending mailbox** preference.

Leave **From address** blank unless you have a specific reason to set it. When it is blank, Exchange uses the sending mailbox, and the message appears from that mailbox's address.

If **From address** is a different mailbox, the sending mailbox needs **Send As** on that other mailbox. Without Send As, Exchange Online rejects the message. Microsoft's SMTP documentation describes the same rule for client submission: sending as a different account requires Send As, and the failure is `5.7.60 Client doesn't have permissions to send as this sender.` Graph reports authorization failures on `sendMail` rather than by returning an SMTP reply to the hub. Check the driver's `lastError` attribute and the mailbox message trace if a message is accepted and then does not arrive.

Send on Behalf is a different permission and produces a "sent on behalf of" message. This driver does not request Send on Behalf. Use Send As when the From address differs from the sending mailbox.

The From address must be a mailbox or recipient the tenant recognizes. An arbitrary external From address will not be accepted as the sender.

## 3. Install the driver on Hubitat

1. Open the hub and go to **Drivers Code**.
2. Choose **New Driver**.
3. Paste the contents of `hubitat-graph-mail-driver.groovy`.
4. Save the driver.
5. Go to **Devices > Add Device > Virtual**.
6. Name the device and set **Type** to **Microsoft Graph Mail Notification**.
7. Open the device and fill in **Preferences**:

| Preference | Value |
| --- | --- |
| Directory (tenant) ID | Tenant ID from the app overview |
| Application (client) ID | Client ID from the app overview |
| Client secret value | Secret **Value**, not the secret ID |
| Sending mailbox | Mailbox the app is allowed to send as, for example `hubitat@yourdomain.com` |
| From address | Leave blank to send as the sending mailbox |
| From display name | Optional |
| Default recipient(s) | One address, or several separated by commas |
| Default subject | Used by `deviceNotification` |
| deviceNotification body format | `text` or `html` |
| Save a copy to Sent Items | Off by default |
| HTTP timeout | Seconds. Default 20 |
| Token refresh skew | Seconds before expiry to request a new token. Default 300 |
| Debug logging | On by default, and the driver turns it off after 30 minutes |
| Description logging | Info messages for successful sends |

8. Save preferences.
9. Run **sendTestEmail**.
10. Confirm `status` becomes `sent`, `lastHttpStatus` is `202`, and `tokenStatus` is `acquired` or `refreshed`.

A `202` response means Graph accepted the send request. It does not prove the recipient's server delivered the message. Use message trace in the Exchange admin center if the mail does not arrive.

## Usage

The device has the **Notification** capability, so the Notifications app, Rule Machine, and other apps that pick a notification device can call it.

`deviceNotification` sends the notification text to the default recipient list, using the default subject and the configured text or HTML format.

Custom commands:

- `sendEmail(to, subject, body)` sends a plain-text message. `to` may be one address or several separated by commas or semicolons.
- `sendHtmlEmail(to, subject, htmlBody)` sends an HTML body.
- `refreshToken` requests a new access token immediately.
- `clearToken` deletes the cached token.
- `sendTestEmail` sends a short test message to the default recipient.

Rule Machine example: **Run Custom Action** on this device, command `sendEmail`, with string parameters for the recipient, subject, and body.

The driver caches the Graph access token in device state and requests a new one when the cached token is inside the refresh skew, or when `sendMail` returns HTTP 401. Client credentials does not issue a refresh token. "Refresh" means a new client-credentials token request. The token is stored in the hub's device state. Anyone who can read the hub backup or the device state can read a still-valid token. Clear it with `clearToken` if that matters for your backups.

Status attributes:

| Attribute | Meaning |
| --- | --- |
| `status` | `not configured`, `ready`, `sending`, `sent`, or `error` |
| `lastError` | Last failure, including Graph or token error code and message when the response body is available |
| `lastHttpStatus` | HTTP status of the last token or send call that reported one |
| `lastSent` | Time the last send was accepted |
| `lastRecipient` | Recipients of the last attempt |
| `lastSubject` | Subject of the last attempt |
| `tokenStatus` | `none`, `cached`, `acquired`, `refreshed`, or `error` |
| `tokenExpires` | Local hub time when the cached token expires |

Failures are also written to the hub log. The driver does not log the client secret or the access token.

Typical errors:

- Token HTTP 401 or `invalid_client`: wrong client ID, wrong secret value, or an expired secret.
- Token error about the tenant: wrong tenant ID.
- `sendMail` HTTP 403: admin consent missing, `Mail.Send` missing, or the application access policy denies this mailbox.
- `sendMail` HTTP 404: sending mailbox name or object ID is wrong.
- `sendMail` HTTP 429: Graph throttled the call. Send again later.
- Send As rejection: From address differs from the sending mailbox and Send As is not granted.

## Office 365 SMTP notes

These notes explain why Graph is the default. They are not a second supported send path in this driver.

As of December 2026, Microsoft's published timeline is:

- Through December 2026, SMTP AUTH Basic authentication behaves as it did before.
- At the end of December 2026, Basic authentication for SMTP AUTH is disabled by default on existing tenants. An administrator can turn it back on.
- Tenants created after December 2026 cannot use SMTP AUTH Basic authentication by default. OAuth is the supported method.
- In the second half of 2027, Microsoft will announce the final removal date.

A normal user can still use username and password for SMTP AUTH today only when all of these are true: the tenant still allows Basic authentication, SMTP AUTH is enabled for that mailbox, security defaults are not blocking it, and no authentication policy disables Basic authentication for SMTP. Many tenants already have SMTP AUTH off by default. After the end of December 2026, an existing tenant keeps Basic authentication only if an admin re-enables it. New tenants should plan on OAuth.

Office 365 client submission is `smtp.office365.com` on port 587 with STARTTLS and TLS 1.2 or TLS 1.3. Microsoft documents that port 465 is not the client-submission endpoint. Hubitat `interfaces.rawSocket` can open implicit TLS with `secureSocket: true`, but the published interface has no method to upgrade an open connection with STARTTLS. Hubitat staff stated in June 2026 that the built-in Email Notification driver does not support STARTTLS. This driver therefore does not speak SMTP to Office 365.

## Limits

- Plain text or HTML only. No attachments, CC, BCC, or reply-to.
- At most 50 recipients per message. Exchange Online also applies its own recipient and rate limits.
- Body length is capped at 100000 characters by the driver.
- The driver sends one message at a time (`singleThreaded`).
- HTTP calls are synchronous and block the driver until Graph responds or the timeout expires.
- The hub must be able to reach `login.microsoftonline.com` and `graph.microsoft.com` over HTTPS.

## What was checked

Checked in this environment:

- Hubitat raw socket documentation: TLS is selected with `secureSocket` at connect time. The documented options do not include a STARTTLS upgrade.
- Hubitat community and staff posts from 2026: the built-in email driver reports that SMTP STARTTLS is not supported.
- Microsoft documentation and the January 2026 Exchange team timeline for SMTP AUTH Basic authentication.
- Microsoft Graph `sendMail`, client-credentials token request, application access policies, and RBAC for Applications.
- Groovy syntax of the driver, compiled with Groovy 2.4.21 against local stubs of the Hubitat driver APIs.
- A local stub harness that exercised token caching, token reuse, a forced refresh, a 401 retry, multiple recipients, HTML send, and error attributes. The harness does not run Hubitat firmware.

Not tested:

- Saving or running the driver on a Hubitat hub.
- A real Entra token request.
- A real Graph `sendMail` call.
- Application access policy or RBAC behavior in a tenant.
- Send As, message trace, or delivery to an external recipient.
- Hubitat's exact `httpPost` timeout units, exception shape, and JSON parsing on current firmware. The driver reads both a map response and a thrown HTTP exception, but that behavior was not observed on a hub.
