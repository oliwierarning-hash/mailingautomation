# mailingautomation

Send personalised cold-outreach emails to a list of companies, automatically, every day.
Contacts live in a **Google Sheet**; emails go out through **SMTP** (Gmail / Google Workspace by
default); the whole thing runs on **GitHub Actions**, so no server and no open laptop are needed.

What it does:

- Reads the first tab of your Google Sheet and picks rows that were not contacted yet.
- Sends one separate email per recipient (never CC/BCC), with an optional attachment.
- Fills `{{placeholders}}` in the subject and body from the sheet columns (`{{first_name}}`, `{{company}}`, ...).
- Writes the result back to the sheet after **every** email (`sent`, `sender`, `sent_at`, `error`), so a crash never causes duplicates.
- Respects a **daily limit**, pauses 20-40 s between emails, skips duplicate addresses.
- Produces an Excel report for every run (Actions run page, "Artifacts").
- Has a dry-run and a test mode, so you can check everything before the first real send.

```
.github/workflows/mailing.yml   the schedule + manual run button
mailing/send.py                 the sender
mailing/config.ini              SMTP + limits (no secrets)
mailing/subject.txt             email subject
mailing/template.html           HTML body
mailing/template.txt            plain-text body (fallback)
mailing/attachments/            every file here is attached to every email
```

---

## 1. Set up (about 20 minutes)

### 1.1 Create the repo from this code
Fork or copy this repository into your own GitHub account / organisation and keep it **private**
(it will hold your templates and, indirectly, access to your mailbox).

### 1.2 Prepare the Google Sheet
Create a Google Sheet. Row 1 is the header. Use the **first tab** only.

| email | first_name | company | sent |
|---|---|---|---|
| anna@acme.com | Anna | Acme GmbH | |
| tom@foo.io | Tom | Foo | |

Rules:

- **`email`** and **`sent`** are required (lower case). Leave `sent` empty for new contacts.
- Add any other columns you like (`first_name`, `company`, `city`, ...). Use them as `{{first_name}}` etc. in the templates (case-insensitive).
- The script adds the columns `sender`, `sent_at` and `error` by itself on the first real run.
- Meaning of `sent`: empty or `no` = will be sent; `yes` = sent; `error` = failed (see `error` column; clear the cell to retry).
- An address that already appears with `yes`/`error` is never mailed again, even if it is listed twice.

### 1.3 Let the script write to the sheet (Google service account)
1. Go to <https://console.cloud.google.com>, create a project (or pick one), and enable the **Google Sheets API**.
2. *IAM & Admin -> Service accounts -> Create service account*. No roles needed.
3. Open the service account -> *Keys -> Add key -> Create new key -> JSON*. A `.json` file downloads. **Never commit it.**
4. Open the JSON, copy the `client_email` value, and **share your Google Sheet with that address as Editor**.

### 1.4 Mailbox: Gmail / Google Workspace
1. The sending Google account needs **2-Step Verification** turned on.
2. Create an **App Password**: <https://myaccount.google.com/apppasswords> (16 characters). On Google Workspace the admin may need to allow app passwords.
3. SMTP settings are already right in `config.ini` (`smtp.gmail.com`, port `465`).

Other providers work too: change `smtp_host` / `smtp_port` (the script uses SSL on port 465).

### 1.5 GitHub secrets and variables
Repository -> *Settings -> Secrets and variables -> Actions*.

**Secrets** (tab "Secrets"):

| Name | Value |
|---|---|
| `MAIL_PASSWORD` | the Gmail App Password from 1.4 |
| `GOOGLE_SERVICE_ACCOUNT_JSON` | the **entire contents** of the JSON key file from 1.3 |

**Variables** (tab "Variables"):

| Name | Value |
|---|---|
| `SHEET_ID` | the long ID from the sheet URL: `docs.google.com/spreadsheets/d/`**`THIS_PART`**`/edit` |
| `MAIL_LOGIN` | the sending address, e.g. `outreach@yourcompany.com` |
| `MAIL_SENDER_NAME` | the display name, e.g. `Anna Smith, StartBerlin` |
| `MAILING_ACTIVE` | leave **unset** for now; set to `yes` in step 4 to turn the daily schedule on |

(`SMTP_HOST` and `SMTP_PORT` are optional overrides of `config.ini`.)

### 1.6 Write the email
Edit three files in `mailing/`:

- `subject.txt` - one line.
- `template.html` - the HTML body.
- `template.txt` - the same text as plain text.

Use `{{column}}` placeholders (for example `Hi {{first_name}}, I saw that {{company}} ...`).
The files start with `TODO_CONTENT`; the script **refuses to send** while that marker is still there. Delete it when you are done.

Optional: put a PDF (one-pager, deck) into `mailing/attachments/`. Every file in that folder is attached to every email, so keep it small (a few hundred KB).

---

## 2. Test before you send anything

All of these run from the **Actions** tab -> **Mailing** -> **Run workflow**.

1. **mode = `dry-run`** - reads the sheet, shows which addresses would get an email, sends and writes nothing. Open the run log to check the numbers.
2. **mode = `test`**, `test_address` = your own address - sends **one real email** so you can see the subject, the layout and the attachment. Check the spam folder as well.
3. Only then continue.

## 3. Send

- **Manually:** Actions -> Mailing -> Run workflow -> **mode = `send`**. It works through the sheet up to the daily limit.
- **Every day automatically:** set the repository variable `MAILING_ACTIVE` to `yes`. The workflow then runs around **10:00-11:00 Berlin time** each day (several triggers in that window, so a skipped GitHub run is not a problem; the daily limit and the sheet make repeated runs harmless). To stop it, delete the variable or set it to anything other than `yes`.

After every run: open the run page -> **Artifacts** -> `mailing-report-...` for the Excel report (sent / errors / skipped), and look at the `sent` / `sent_at` / `error` columns in the sheet.

---

## 4. Settings (`mailing/config.ini`)

| Setting | Meaning | Default |
|---|---|---|
| `daily_limit` | maximum emails per day | 50 |
| `pause_min_s`, `pause_max_s` | random pause between emails (seconds) | 20 / 40 |
| `smtp_host`, `smtp_port` | mail server | `smtp.gmail.com`, 465 |
| `unsubscribe_mail` | address in the `List-Unsubscribe` header | the login |

**Deliverability tips:** with a brand-new mailbox start at 20-30 per day for a week and raise slowly (Gmail allows about 500 per day for normal accounts and 2,000 for Workspace, but cold volume that high will land you in spam). Use a real signature, keep the text short and personal, avoid link-heavy HTML, and send from a domain with SPF, DKIM and DMARC set up. A send takes about 100 x 30 s = 50 minutes for 100 emails, which is normal.

**Time zone / time window:** the gate in `.github/workflows/mailing.yml` uses Berlin time. To change the hour, edit the two hours in the `Gate` step and the `cron` line (cron is in UTC).

## 5. Run it on your own computer (optional)

```bash
pip install -r mailing/requirements.txt
export MAIL_PASSWORD="your-app-password"
export GOOGLE_SERVICE_ACCOUNT_JSON="$(cat service-account.json)"
export SHEET_ID="..." MAIL_LOGIN="you@yourcompany.com" MAIL_SENDER_NAME="Your Name"
cd mailing
python send.py --dry-run
python send.py --test you@yourcompany.com
python send.py
```

(On Windows PowerShell use `$env:MAIL_PASSWORD = "..."` instead of `export`.)

## 6. Troubleshooting

| Symptom | Cause / fix |
|---|---|
| `The templates still contain TODO_CONTENT` | Remove the marker from `subject.txt`, `template.html`, `template.txt`. |
| `GOOGLE_SERVICE_ACCOUNT_JSON is missing` | The secret is not set, or has the wrong name. |
| `APIError 403` / `404` from Google | The sheet is not shared with the service account's `client_email`, or `SHEET_ID` is wrong. |
| `Authentication failed` (535) | Wrong `MAIL_PASSWORD`; use an **App Password**, not your normal password. |
| `sent` shows `error` for a row | See the `error` column. Fix the cause, clear the cell, and it is retried on the next run. |
| Scheduled run did not start | GitHub sometimes delays or skips scheduled runs. The window has several triggers; you can always start it by hand. Check that `MAILING_ACTIVE` is `yes`. |
| Nothing is sent but the run is green | Either the daily limit is reached, or there are no unsent rows, or (on a scheduled run) the Berlin hour is outside 10-11. |

## 7. Legal note (please read)

Cold email is regulated. In Germany and most of the EU, unsolicited **marketing emails to companies** generally need prior consent or a very narrow "presumed interest" basis (UWG section 7, GDPR). Check with a lawyer before you mail at scale, always identify yourself and your company, include an easy way to unsubscribe, and **remove anyone who objects** (put them in the sheet with `sent = yes` so they are never contacted again). You are responsible for how you use this tool.
