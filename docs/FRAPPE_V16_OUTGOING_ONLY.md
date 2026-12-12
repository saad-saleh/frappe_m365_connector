# Frappe v16 / Frappe Cloud: outgoing-only setup with a shared mailbox

This guide covers one deployment shape: **send Frappe's outgoing email through
Microsoft Graph from a single Microsoft 365 shared mailbox**, with **no incoming
sync**, using an Entra app registration whose access is limited to that mailbox
by **Exchange Online RBAC for Applications**. SMTP AUTH is not used, and
Entra Security Defaults can stay enabled.

The rest of the app (incoming sync, calendar sync, the Outlook add-in, Entra
provisioning, drafts) is out of scope and needs wider permissions; see
[What must stay switched off](#what-must-stay-switched-off).

## Requirements

| Item | Requirement |
|------|-------------|
| Frappe Framework | `>=16.0.0,<17.0.0` (declared in `pyproject.toml` under `[tool.bench.frappe-dependencies]`) |
| Python | Whatever your Frappe v16 bench uses (Frappe v16 requires Python 3.14) |
| Python packages | `msal>=1.24.0`, `requests>=2.31.0` (installed automatically) |
| Other Frappe apps | None. ERPNext/HRMS are not required, and the app does not import them |
| App name | `m365email` (the repository name differs from the app name) |

## Install on a Frappe Cloud private bench

1. Frappe Cloud dashboard → your **v16** bench group → **Apps** → **Add App** → **GitHub**.
2. Repository: this fork's URL. Branch: `main`.
3. Frappe Cloud reads `[tool.bench.frappe-dependencies]` from `pyproject.toml`;
   the `frappe = ">=16.0.0,<17.0.0"` entry is what lets it accept the app for a v16 bench.
4. Deploy the bench, then install **m365email** on the **test** site only.
5. Installation (and every later `migrate`) runs
   `m365email.m365email.custom_fields.create_m365_custom_fields`, which adds
   `M365` to Email Account → Service and adds the `m365_*` custom fields to
   Email Account, Email Queue, Communication and Event.

## Configure outgoing-only sending

### 1. M365 Email Service Principal Settings (new record)

| Field | Value |
|-------|-------|
| Service Principal Name | Any label |
| Tenant ID | Your Entra tenant (directory) ID |
| Client ID | The existing app registration's Application (client) ID |
| Client Secret | The existing client secret. Stored encrypted by Frappe; never commit it anywhere |
| Authority URL | Leave blank (defaults to `https://login.microsoftonline.com/<tenant>`) |
| Scopes | Leave the default `https://graph.microsoft.com/.default` |
| Enabled | ✔ |
| **Enable Auto-Provisioning** | **✘ leave off** (otherwise the app may create Email Accounts for other users) |

Use **Test Connection**. It only acquires a token and does not call Graph.

### 2. Email Account for the shared mailbox (new record)

| Field | Value |
|-------|-------|
| Email Address | The shared mailbox address that the app is allowed to send as |
| Service | `M365` |
| Service Principal | The record from step 1 |
| M365 Account Type | `Shared Mailbox` |
| Auth Method | Leave `Basic` (do **not** choose OAuth; that is Frappe's own OAuth flow, not this app) |
| **Enable Outgoing** | ✔ |
| **Default Outgoing** | ✔ |
| **Enable Incoming** | **✘ leave off** |
| **Sync Calendar Events** (`m365_sync_events`) | **✘ leave off** |
| Linked User / User Default | Leave empty for a shared mailbox |

No SMTP server, port or password is needed. M365 accounts skip SMTP validation.

### 3. Send a test

Send an email from any document (or `frappe.sendmail(...)` from the console).
The Email Queue row will show **Send via M365** = 1 and **M365 Account** = the
shared mailbox account. A user-initiated send is delivered immediately by a
short background job; anything else goes out with the normal queue flush.

## Microsoft 365 permissions actually needed

For outgoing-only sending this app makes exactly one kind of Graph call:

```
POST https://graph.microsoft.com/v1.0/users/{shared-mailbox}/sendMail   (MIME body)
```

plus token acquisition (client-credentials flow). The only permission involved
is the **`Mail.Send` application permission, scoped to the shared mailbox**.

* `Mail.Read`, `Mail.ReadWrite`, `User.Read.All`, `Calendars.*` and all other
  permissions in `README_SETUP.md` are **not** needed for outgoing-only use.
* **Exchange RBAC for Applications:** grant the service principal the
  `Application Mail.Send` role with a management scope that covers only the
  shared mailbox. Do **not** also grant tenant-wide `Mail.Send` admin consent
  in Entra. Entra consent and Exchange RBAC grants are combined, so a
  tenant-wide Entra grant would let the app send as any mailbox.
* Older guidance in `SENDING_SETUP.md` ("send as any user") describes
  tenant-wide consent. It does not apply to this setup.

### How the code fits a mailbox-scoped grant

* Sends always target `/users/{email_id of the M365 Email Account}`. If
  Frappe's sender is another address (for example the logged-in user), the app
  falls back to the **Default Outgoing** M365 account, rewrites the `From`
  header to that mailbox, and keeps `Reply-To`. So it never asks Graph to send
  as a mailbox outside the scope, provided no other M365 Email Accounts exist
  and auto-provisioning is off.
* Scheduled jobs that still run with incoming disabled:
  `refresh_all_tokens` (hourly) and `validate_service_principals` (daily) only
  acquire tokens. `sync_all_email_accounts` and `sync_all_calendar_events`
  only process accounts with `enable_incoming` / `m365_sync_events` checked,
  so with those off they make no Graph calls.
* Graph saves a copy in the shared mailbox's **Sent Items**, which is covered by the same grant.
* Exchange RBAC changes can take time to propagate. A `403 ErrorAccessDenied`
  right after a scope change is usually propagation delay and can be retried later.

## What must stay switched off

These features call Graph endpoints that need permissions a `Mail.Send`-only,
mailbox-scoped principal does not have. They fail with 403 errors rather than
doing anything unsafe, but they are not supported in this setup:

* Incoming sync (`Enable Incoming`), folder pickers, manual sync APIs
* Calendar event sync (`m365_sync_events`)
* `get_shared_mailboxes` / `get_available_folders` API helpers
* Auto-provisioning, Entra account provisioning and welcome mail
* Outlook "Send to ERP" add-in, `draft_mail.py`, `mailbox_folder.py`

## Frappe v16 compatibility notes (this fork)

* `pyproject.toml` declares `[tool.bench.frappe-dependencies] frappe = ">=16.0.0,<17.0.0"`.
* `M365EmailQueue.send()` now applies core's `can_send_now()` and v16's
  atomic `claim()` before sending through Graph. Without them, a row could be sent
  twice when the scheduled flush and the instant-send job ran together, and
  muted email or a suspended queue was ignored.
* The `communication.email.make` override now delegates to Frappe core, so
  v16's permission checks and arguments (`in_reply_to`, `letterhead`,
  `print_settings`, `raw_html`, `add_css`, `print_style`) are kept. The only
  addition is the instant send of user-initiated emails.

## Known limitations / not yet verified

* Verified statically and with mocked unit tests against Frappe 16.65.0
  sources on Python 3.14. **No end-to-end send was run on a live Frappe v16
  site.** Confirm on the test site before production.
* Frappe Cloud build and install of this fork have not been run yet.
* Email Account fields that are not on the base form (`m365_*`) are custom
  fields; the app's `email_account.js` hides SMTP/IMAP fields for M365 accounts.
  The v16 form layout was not visually checked.
* The app installs global overrides for **all** Email Accounts and the Email
  Queue (`override_doctype_class`) and patches `EmailAccount.find_outgoing` at
  import time. Existing non-M365 Email Accounts on the same site keep working
  through the parent classes, but they share that code path.
* Large attachments: `sendMail` with a MIME body is limited by Graph's request
  size (about 4 MB for the request body). Bigger messages fail with an error on the
  Email Queue row.
