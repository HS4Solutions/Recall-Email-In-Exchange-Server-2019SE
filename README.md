# Recall-Email-In-Exchange-Server-2019SE
Recall Email In Exchange Server 2019SE
# Safe Way to Recall Mails

A Windows GUI tool for Exchange administrators to find, track and permanently remove a mis-sent email from internal mailboxes, with a backup and an audit trail.

- **Platform:** Microsoft Exchange Server 2016 / 2019 (designed for 2019 CU15), on-premises
- **Script:** `Safe Way to Recall Mails.ps1` (PowerShell 5.1 + Windows Forms)
- **Engine:** `Search-Mailbox` (Exchange Management Shell)

> **Warning:** Delete is **permanent**. The tool copies each item to an audit mailbox first, but always scan and log-run before deleting.

---

## 1. Requirements

| Item | Details |
|---|---|
| Where to run | Exchange server or any PC with Exchange Management Shell (EMS), as Administrator |
| Admin roles | **Mailbox Search** and **Mailbox Import Export** (button 1 can grant them) |
| Audit mailbox | A dedicated mailbox that stores backup copies (not a recipient of the mail) |
| Change approval | Raise a CR first (template: `CR_Delete_MisSent_Email_Exchange.docx`) |

### Create the audit mailbox (one time)
```powershell
Get-MailboxDatabase -Status | ft Name,DatabaseSize,AvailableNewMailboxSpace
$pw = Read-Host "Password" -AsSecureString
New-Mailbox -Name "AuditMailbox" -Alias auditmailbox -UserPrincipalName auditmailbox@yourdomain.com `
  -Database "YOUR-DB-NAME" -Password $pw -ResetPasswordOnNextLogon $false
Set-Mailbox AuditMailbox -HiddenFromAddressListsEnabled $true
Set-User AuditMailbox -Notes "Temporary audit mailbox for CR [CR number]. Restricted: Information Security access only. Delete after retention approval."
```
Limit access to Information Security. The mailbox holds copies of the sensitive message.

---

## 2. Start the tool

1. Copy `Safe Way to Recall Mails.ps1` to the Exchange server (for example `C:\Tools`).
2. Open **Exchange Management Shell** as Administrator.
3. Run:
   ```powershell
   cd C:\Tools
   .\Safe Way to Recall Mails.ps1
   ```
   If scripts are blocked:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\Safe Way to Recall Mails.ps1
   ```

---

## 3. The window

### Mission brief (inputs)

| Field | What to enter |
|---|---|
| **Sender (from)** | Sender address, e.g. `example @yourdomain.com` |
| **Subject** | Exact subject words. **Required**, so the query can never match everything from the sender |
| **Sent from / Sent to** | Date range of the message (same day for one date) |
| **Distribution groups** | Groups that received the mail, comma separated. The tool expands them (including nested groups) into mailboxes |
| **Extra mailboxes / addresses** | One per line: direct recipients, the sender (to clear Sent Items), shared mailboxes, external addresses |
| **AUDIT mailbox** | Mailbox where backup copies are stored. Must not be one of the targets |
| **Backup folder base name** | Folder name prefix in the audit mailbox. The tool adds `-LOG` or `-BACKUP` |
| **Max items / mailbox** | Safety limit (default 1). Raise it only if you understand why a mailbox has more matches |
| **Query preview** | The exact search query that will be used |

### Buttons (use in order)

| Button | What it does |
|---|---|
| **1 CHECK POWERS** | Checks that `Search-Mailbox` is available, shows Exchange versions, offers to grant roles or connect to a remote Exchange server |
| **2 TRACK MESSAGE** | Reads message tracking logs. Shows who received the message and marks **EXTERNAL** recipients in red |
| **3 LOAD TARGETS** | Builds the list of mailboxes. Non-mailboxes and external addresses are flagged and never touched |
| **4 SCAN (estimate)** | Counts matches in each mailbox. Nothing is deleted. A good scan unlocks Delete |
| **5 LOG RUN (copy only)** | Copies matching items to the audit mailbox so you can inspect them. Nothing is deleted |
| **6 DELETE (with backup)** | Copies items to the audit mailbox, then permanently deletes them from the targets |
| **7 VERIFY** | Scans again. The result should be 0 items |
| **8 RESTORE** | Copies backed-up items from the audit mailbox into a mailbox you choose |
| **EXPORT REPORT** | Saves the target list (and tracking results) as CSV |

The **Target mailboxes** tab shows each mailbox with its status (READY, FOUND, CLEAN, DELETED, EXTERNAL, ERROR) and item count. The **Message tracking** tab shows delivery events. The log panel at the bottom shows every action.

---

## 4. Step-by-step procedure

1. Get the CR approved and note the message details (sender, date/time, recipients, subject).
2. Start the tool and fill in **Sender**, **Subject**, **dates**, **groups**, **extra mailboxes** and **AUDIT mailbox**.
3. Click **1 CHECK POWERS**. Fix any role problem and restart the shell if roles were granted.
4. Click **2 TRACK MESSAGE**. Note any **EXTERNAL** recipient. Exchange cannot recall mail that already left your organisation.
5. Click **3 LOAD TARGETS** and review the list.
6. Click **4 SCAN**. Confirm the counts look right: usually 1 per recipient, and 1 or 2 for the sender.
   - If a mailbox has more matches than the limit, the tool asks whether to raise the limit. Check with **5 LOG RUN** first if unsure.
7. (Recommended) Click **5 LOG RUN**, then open the audit mailbox and check the copied items are the right message.
8. Click **6 DELETE**, read the summary, type `DELETE` and click **EXECUTE**.
9. The tool verifies automatically. You can also click **7 VERIFY**. Expected: `MISSION COMPLETE - 0 copies remain`.
10. Click **EXPORT REPORT**, attach the CSV and the log file to the CR, and report any external recipient to Information Security.
11. After retention approval, delete the audit mailbox.

---

## 5. Safety features

- **Subject is mandatory.** The query always includes sender, date and subject.
- **Delete is locked** until a scan of the *same query* succeeds. Changing any input locks it again. The button is grey when locked.
- **Item limit.** A mailbox with more matches than the limit blocks the unlock until you confirm.
- **Backup first.** Each deleted item is copied to the audit mailbox (`<base>-BACKUP`).
- **Typed confirmation.** You must type `DELETE`.
- **External addresses are never touched** and are flagged.
- **Audit mailbox protection.** It cannot be a target.
- **Log file.** Every action is written to `Safe Way to Recall Mails_<date>_<time>.log` next to the script.

---

## 6. Output files

| File | Content |
|---|---|
| `Safe Way to Recall Mails_YYYYMMDD_HHMMSS.log` | Full action log |
| `Safe Way to Recall Mails_report_YYYYMMDD_HHMMSS.csv` | Targets, status, item counts |
| `Safe Way to Recall Mails_report_..._tracking.csv` | Message tracking results (if you ran step 2) |

Files are saved in the script folder (or `%TEMP%` if the script was pasted into the shell).

---

## 7. Troubleshooting

| Problem | Cause / fix |
|---|---|
| **Delete button is grey** | You have not scanned yet, the scan found 0 items, a mailbox exceeded the item limit, or an input changed after the scan. Click **4 SCAN** again and accept the limit prompt if appropriate |
| `Search-Mailbox` not found | Roles missing or you are not in EMS. Use **1 CHECK POWERS** to grant roles or connect, then restart the shell |
| Scan finds 0 items | Subject or dates differ. Use words from the subject exactly and check the date range. Time zone can shift late-evening mail to the next day, so set Sent to one day later |
| A mailbox has 2 items | Normal for the sender (Sent Items plus another copy). Use LOG RUN to inspect, then raise the limit |
| A group address shows as a mailbox | It is a mailbox, not a distribution group. Check with `Get-Recipient <address> \| fl RecipientTypeDetails` and place it in the correct field |
| Audit mailbox error | The mailbox does not exist, or it is also in the targets list |
| Item still found after delete | Mailbox on litigation/retention hold, or the item sits in Recoverable Items. Check hold settings |
| Restore returns duplicates | Restore copies every matching item in the audit mailbox. Use it only when needed |

---

## 8. Limitations

- Cannot delete mail from **external** mailboxes (Gmail, etc.).
- Cannot recall copies already **forwarded, downloaded (POP/IMAP) or synced** to devices.
- Mailboxes on **litigation hold** may keep a copy.
- `Search-Mailbox` is a legacy cmdlet. It is available on Exchange 2019 CU15 but not in Exchange Online.
- Not tested on every environment: run a test with a test mailbox first.

---

## 9. Manual equivalent (without the GUI)

```powershell
$members = Get-DistributionGroupMember Example@yourdomain.com -ResultSize Unlimited | Select -Expand PrimarySmtpAddress
$targets = $members + "example @yourdomain.com" + "example@yourdomain.com" | Sort -Unique
$query   = 'from:example@yourdomain.com AND sent:2026-12-08 AND subject:"YOUR SUBJECT"'

$targets | Search-Mailbox -SearchQuery $query -EstimateResultOnly
$targets | Search-Mailbox -SearchQuery $query -TargetMailbox "AuditMailbox" -TargetFolder "MisSent-BACKUP" -DeleteContent -Force
$targets | Search-Mailbox -SearchQuery $query -EstimateResultOnly   # should be 0
```
