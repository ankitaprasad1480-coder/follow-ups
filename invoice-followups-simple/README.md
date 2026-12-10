# Invoice Follow-ups (simple version)

Sends one reminder email per overdue invoice from **finance@mydigimenu.com**, using your Google Sheet (tab **Outstanding_Invoices**).

There are only 2 files to install:

| File | Where it goes |
|---|---|
| `index.html` | Your GitHub repository, at the **top level** (not inside a folder) |
| `Code.gs` | Your Google Sheet → Extensions → Apps Script |

The Apps Script part only reads the sheet and sends emails. Screens and wording are all in `index.html`, so future changes only mean replacing `index.html` on GitHub, with no new deployment.

---

## Setup (once, about 10 minutes)

### 1. Apps Script (signed in as finance@mydigimenu.com)
1. Open the Google Sheet → **Extensions → Apps Script**.
2. Click **Code.gs** on the left, then press **Cmd+A**, paste the new `Code.gs` and press **Cmd+S**.
3. Optional, to add your Gmail signature to the emails: on the left click **Services +** → **Gmail API** → **Add**.
4. Click **Deploy → New deployment**. Click ⚙ next to "Select type" → **Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone**
   - Click **Deploy** and allow access if Google asks.
5. **Copy the Web app URL** (it ends in `/exec`).
6. Go back to the sheet and reload the page. Open the new menu **Invoice Follow-ups → Show web app access key** and copy the key.

### 2. GitHub
1. Open `github.com/ankitaprasad1480-coder/follow-ups` (the main page, not a folder).
2. **Add file → Upload files** → drag in `index.html` → **Commit changes**.
3. Wait 1–2 minutes. The app is at **https://ankitaprasad1480-coder.github.io/follow-ups/**, and this address never changes.
   You can delete the old `invoice-followups-…` folders.

### 3. Connect
Open the address above, paste the **Web App URL** and **access key**, and click **Connect**.

---

## Using it
- **Test mode is ON at the start.** Every email goes only to the test address (finance@mydigimenu.com) and the sheet is not changed. When the test emails look right, click **Turn off test mode & go live**.
- **Send all due** sends a reminder to every invoice that is due, using the draft set for its tone.
- **Preview / edit** on a row: pick any draft, or write your own subject and message, then click **Send now**.
- **Send to selected**: tick invoices, choose a draft (or Automatic), then send.
- **Message drafts** tab: edit the wording, add or delete drafts, and choose which draft each tone uses. Drafts are saved in a sheet tab called **Email_Drafts**.

| Days overdue | Tone | Repeats every |
|---|---|---|
| 1–7 | Gentle | 7 days |
| 8–15 | Polite | 7 days |
| 16–30 | Firm | 5 days |
| 31–60 | Urgent | 4 days |
| 61+ | Final | 3 days |

No email is sent when **Balance Due is 0** (paid), **Days Overdue is 0**, or the **Client Email** is missing.
Each live email updates **Last Follow-up Date**, **Follow-up Count** and **Email Status** in the sheet.
Several emails in one cell are fine (separated by commas, spaces or new lines).

Placeholders you can use in drafts: `{name}` `{client}` `{invoiceNo}` `{amount}` `{dueDate}` `{invoiceDate}` `{days}` `{details}` `{payment}`.

## If something goes wrong
The app tells you what to do. The common cases:

| Message | Fix |
|---|---|
| "older Apps Script" | Do step 1 again (paste Code.gs, **New deployment**) and connect with the new URL. |
| "access key is wrong" | Sheet → Invoice Follow-ups → Show web app access key. |
| "sign-in or error page" | The deployment must be Execute as **Me**, access **Anyone**. |
| Page 404 on GitHub | `index.html` must be at the top level of the repository. |
