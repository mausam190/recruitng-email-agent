# Paste email addresses and send the job description

**After setup, email addresses are the only information you enter for each list.**

1. Double-click **Start Email Agent.cmd**. It opens a private page on this PC in your default browser. Keep the launcher window open while it runs.
2. Paste the addresses into **Candidate email addresses**. New lines, commas, semicolons and spaces all work. Click **Preview emails**.
3. Check the greeting, recipient and wording. Click **Send N emails via Outlook** to approve exactly the displayed batch. For a longer list, click **Preview remaining addresses** after the batch finishes. Your pasted list stays in the box.

For example, `sarah.jones@example.com` gets **Hi Sarah,**. An ambiguous handle like `j.smith@example.com` or a shared inbox like `info@example.com` gets **Hi there,**. The guess uses the part before the @ sign. Some addresses place the surname first, so check the preview. Every recipient gets an individual message.

Use the **Microsoft 365 or Outlook.com mailbox** you open in the new Outlook app. The script signs in to Microsoft through your browser and sends through Microsoft Graph. You can see submitted messages in Outlook’s **Sent Items**. Any third-party IMAP mailbox added to the app needs its own provider’s sending service. [Microsoft Graph sendMail](https://learn.microsoft.com/en-us/graph/api/user-sendmail?view=graph-rest-1.0)

**Already using the Outlook version?** Extract the new ZIP to a temporary folder. Copy these updated files into your original working folder: **Start Email Agent.cmd**, `paste_emails.py`, `paste_window.html`, `recruit.py`, `outlook_mail.py`, `email_layout.py`, `kti-logo.png`, `kti-badges.png`, `requirements.txt` and this guide. Keep your own `.env`, job description, opt-out list, `ROLE_ID` and `outreach` folder. For batches of 100 on an existing installation, change both `BATCH_SIZE=100` and `DAILY_CAP=100` in your current `.env`. Save it and double-click the launcher in your original folder. It installs the updated packages on first launch. This preserves your previous sends and skips anyone already contacted for this role.

## 1. Set up the folder

Extract the whole ZIP first. Keep all its files in the same folder on one computer. **On Windows with Python installed, double-click Start Email Agent.cmd.** It creates the virtual environment, installs the packages and creates `.env` from the example if needed. Then enter your sender settings, save the JD, and follow step 5 for Outlook.

For manual installation on Windows, open the extracted folder in File Explorer, click the address bar, type `powershell` and press Enter.

Use Python 3.11, 3.12 or 3.13. On Windows, run these commands one line at a time. A virtual environment gives the script its own Python packages.

```powershell
py --version
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
Copy-Item .env.example .env
notepad .env
```

On macOS or Linux, open Terminal in the extracted folder and run these commands. Then open `.env` in a text editor.

```sh
python3 -m venv .venv
./.venv/bin/python -m pip install -r requirements.txt
cp .env.example .env
```

## 2. Save the role once

| File                   | What to enter                                                                                                                                                                                                                                                                                                      |
| ---------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `job_description.docx` | Open in Word, press **Ctrl+A** (Mac **Cmd+A**), replace the template with the candidate-facing JD, and save. Include the facility, location, arrangement, requirements and candidate pay range only when known. Paste text or a table. Retype details that exist only in a screenshot, text box, header or footer. |
| `do_not_contact.csv`   | Leave the `Email` header in place. Add one opted-out email address per line and save. Check the reply inbox and add every “stop” reply here before your next batch. This is a manual step. The list applies across all roles and is checked again just before each send.                                           |
| `job_description.pdf`  | Optional. In Word, export the same JD as a PDF with this exact filename beside the script. Set `ATTACH_PDF=true` **before** the dry run. Open the PDF to verify its contents.                                                                                                                                      |

Use the same saved Word file for all lists for this opening. The paste window skips invalid addresses, duplicates, opt-outs and earlier sends for this role. Address matching ignores case. The preview identifies how many entries were skipped for each reason.

## 3. Fill in .env

**To draft on Groq’s free plan**, sign in to GroqCloud, keep the organisation on **Free**, and create a key. Add these two lines to your existing `.env`. Replace the example value with the key you copied. Your existing Microsoft client ID, tenant ID and mailbox settings continue to handle sending. [Create a Groq key](https://console.groq.com/keys) · [Check your organisation’s limits](https://console.groq.com/settings/limits)

```env
AI_PROVIDER=groq
GROQ_API_KEY=your_groq_key_here
```

The agent uses Groq-hosted GPT-OSS 20B. Previewing a new JD typically takes two API requests in paste mode. The agent reuses the resulting message for later candidate lists for the same role and settings. When Groq returns a rate-limit error, wait until its window resets and try Preview again. Existing installations use OpenAI unless you explicitly select Groq.


| Setting                        | What to enter                                                                                                                                                                                                                                                                           |
| ------------------------------ | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `ROLE_ID`                      | Use one permanent identifier per opening, e.g. `kti-3506932`. Use the same ID for reruns, JD edits and new candidate lists. Assign a new ID for a different requisition.                                                                                                                |
| `RECRUITER_NAME` and `COMPANY` | The template uses **Mausam** and **KTI Health**. Change either to match your signature.                                                                                                                                                                                                 |
| `REPLY_TO`                     | The mailbox you monitor for candidate replies and opt-outs. Use your primary Outlook address here if it will also send the emails; otherwise set `OUTLOOK_ADDRESS` separately before drafting.                                                                                          |
| `OPENAI_API_KEY`               | Only needed with `AI_PROVIDER=openai`. Put your OpenAI project key here. Drafting, including a dry run, makes API requests and may incur charges. Keep the local `.env` and your keys private. [Create an API key](https://platform.openai.com/api-keys) · [OpenAI quickstart](https://developers.openai.com/api/docs/quickstart) |
| `BOOKING_LINK`                 | Leave blank to ask candidates to reply with a time and number for **you to call them**. An optional HTTPS scheduling URL adds a booking option.                                                                                                                                         |
| `BATCH_SIZE` and `DAILY_CAP`   | Defaults are 100 per approved batch and 100 per UTC calendar day across all roles in this folder. Use `BATCH_SIZE=1` for a first live test.                                                                                                                                               |
| `DRY_RUN`                      | Leave `true` for your first preview. Once ready to send, set it to `false`. The paste window still requires a fresh preview and an explicit Send click for every batch.                                                                                                                                                                                    |

For paste mode, the script sends the saved JD to your chosen AI provider to extract the role facts, then builds one reusable introduction and pitch from the verified details. It inserts the greetings on your PC. The addresses and inferred names stay out of the AI requests. In the optional Excel workflow, current title and skills are also used for drafting. Matching later lists reuse the saved message. Updates to the role, JD, attachment or sender details trigger a new draft. Keep internal client notes out of the candidate-facing JD.

## 4. Preview your first list

Double-click **Start Email Agent.cmd**, paste your own email address as the only entry, and click **Preview emails**. Open each recipient’s row to read the full subject and body. The paste window also saves the review as `outreach/paste_review_<ROLE_ID>.txt`. When the app is in preview-only mode, sending is disabled.

The subject uses the role and named hiring facility, or the role and location if the facility is missing. The opening introduces the recruiter and pitches the role using the facility, location and candidate pay when the JD provides them. The email asks for an updated résumé and a time and number so **you can call the candidate**. For KTI Health, the preview and Outlook message include a formatted signature with the logo, clickable contact details, and the three badges. The saved text review includes the contact details in plain text. The signature email uses `REPLY_TO`. To change the role, update the saved Word file and `ROLE_ID` for the new requisition. Reuse the same `ROLE_ID` for edits to an existing opening.

## 5. Connect new Outlook and approve a live batch

### One-time Microsoft setup

For a company mailbox, your Microsoft 365 administrator may already have an approved app registration for this workflow. Ask for its **Application (client) ID** and **Directory (tenant) ID**. If you manage your own tenant or have permission to register apps, follow these steps.

1. Open the Microsoft Entra admin center. Go to **Entra ID → App registrations → New registration**. Name it **Recruiting email sender**. For your company mailbox, choose **Accounts in this organizational directory only**. For a personal Outlook.com mailbox, register an app that supports **Personal Microsoft accounts**, or use a compatible registration provided to you. [Open Entra](https://entra.microsoft.com/) · [Register an app](https://learn.microsoft.com/en-us/entra/identity-platform/quickstart-register-app)
2. In the app’s **Authentication** settings, add the **Mobile and desktop applications** platform and register the redirect URI **`http://localhost`**. Save it. This allows the browser to return you to the running Python script. [Microsoft desktop sign-in guide](https://learn.microsoft.com/en-us/entra/msal/python/getting-started/acquiring-tokens)
3. Under **API permissions → Add a permission → Microsoft Graph → Delegated permissions**, select **User.Read** and **Mail.Send**. The script uses the first to verify your own sending address and the second to send as you. Only if you plan to attach PDFs of **3 MB or larger**, also add **Mail.ReadWrite** so the script can create a draft and upload the attachment. Your organisation may require administrator consent. [Graph permissions](https://learn.microsoft.com/en-us/graph/permissions-reference) · [Large attachments](https://learn.microsoft.com/en-us/graph/outlook-large-attachments)
4. On the app’s **Overview** page, copy the identifiers into your local `.env`. Use the **Application (client) ID** for `MS_CLIENT_ID` and **Directory (tenant) ID** for `MS_TENANT_ID`. With a personal Outlook.com account, set `MS_TENANT_ID=consumers`. Use the primary address of the mailbox you sign in to for `OUTLOOK_ADDRESS`. Leave it blank if `REPLY_TO` is that same primary address. This desktop app uses browser sign-in; all three settings are identifiers. Enter your Microsoft password only on the Microsoft sign-in page.

**Text to send to IT if needed**

> I use new Outlook for Windows and want to send individually reviewed recruiting emails from my own Microsoft 365 mailbox. Could you provide an approved desktop app registration with the localhost redirect URI and Microsoft Graph delegated User.Read and Mail.Send permissions, plus its application ID and tenant ID? I can use a small PDF for the JD.

### First live test

1. Set `BATCH_SIZE=1` and `DRY_RUN=false` in your local `.env`. Save it. You can leave live sending enabled after the test.
2. In the paste window, preview your own email address and click **Send 1 email via Outlook**. Choose your recruiting account in the Microsoft sign-in window and complete MFA if prompted. Check your inbox and Outlook **Sent Items**.
3. Set `BATCH_SIZE` back to your preferred size (the default is 100). For each real list, **paste → preview → send**. You can keep the app open between lists. Windows keeps an encrypted sign-in cache for this sender under `%LOCALAPPDATA%\RecruitingEmailAgent`. Microsoft may ask you to sign in again when necessary. To forget the account on this PC, close the agent and remove its cache from that folder. [Microsoft authentication extensions](https://github.com/AzureAD/microsoft-authentication-extensions-for-python)
4. The default daily cap is 100 across roles, with 45–90 seconds between attempts. A new day starts at midnight UTC. Re-preview the same pasted list to see the next eligible batch. If you close the app, paste the list again; delivery history and opt-outs are saved.

**Optional Excel workflow.** If you have candidate names, titles or skills in `candidates.xlsx`, the original command `.\.venv\Scripts\python.exe recruit.py` remains available. Use `DRY_RUN=true` to generate the Excel-based review, then `DRY_RUN=false` to approve it in the terminal. Both workflows share the same role history, daily limits and opt-outs.

## 6. Read the results and keep the history

Open **`outreach/results.csv`** after the run. It records the UTC timestamp, role ID, email, status, error and message reference. The CSV column `message_id` contains a local tracking reference for Outlook submissions. Close the CSV before starting the script again, especially if it is open in Excel.

| Status                            | Meaning                                                                                                                                                                                                                                                                             |
| --------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `drafted` / `not_approved`        | A draft is ready, or the operator cancelled the batch.                                                                                                                                                                                                                              |
| `sent`                            | Microsoft accepted the submission for this person and role. Future runs skip it. Inbox delivery can still be affected by bounces or filtering.                                                                                                                                      |
| `skipped_…`                       | The log identifies blanks, invalid addresses, duplicates, opt-outs, previous deliveries or other eligibility changes.                                                                                                                                                               |
| `deferred_…` / `needs_new_review` | A later batch, a new day or a fresh dry run is needed.                                                                                                                                                                                                                              |
| `connection_failed` / `failed`    | The connection or login failed before submission, or Microsoft explicitly rejected the submission. Fix the cause and approve another batch.                                                                                                                                         |
| `uncertain`                       | The connection dropped during handoff, or the script stopped mid-send. The address stays blocked for this role. Check Outlook **Sent Items** using the recipient, subject and timestamp. For larger attachments, an interrupted preparation may leave an unsent copy in **Drafts**. |

Keep **the entire `outreach` folder**, especially `history.sqlite3`, plus `do_not_contact.csv` when you move or back up the script. Reuse the same installation for every role. The daily count covers accepted and uncertain deliveries, including attempts reserved before an interruption. A fresh database or a different role ID creates a different history. The script can only account for emails sent from this installation.

## Troubleshooting

| What you see                                             | What to do                                                                                                                                                                                                                                                                         |
| -------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Windows says `py` is unrecognised                        | Install Python 3.11–3.13, reopen PowerShell and try again. If `python --version` works, use `python -m venv .venv`. [Python for Windows](https://www.python.org/downloads/windows/)                                                                                                |
| Missing module, workbook or `.env`                       | Extract the ZIP. Install with the virtual-environment command in step 1, use that same Python to run, and check full filenames. Windows may hide a second extension such as `.env.txt`.                                                                                            |
| Groq returns 401, 403 or 429 | Check `GROQ_API_KEY` and your organisation’s model access. For 429, wait for the request or token limit to reset. |
| OpenAI returns 401, 403, 404 or 429                      | Check the API key, project billing, model access and rate limits. Restore `OPENAI_MODEL=gpt-4.1-mini` or use an available model supporting Responses structured outputs. Rerun in dry mode. [Structured outputs](https://developers.openai.com/api/docs/guides/structured-outputs) |
| No drafts or “extraction could not be verified”          | Check skip reasons in the CSV. Make sure the JD contains readable body text, a title and clear requirements. Long qualifications can exceed the word limit. Clarify the source wording without changing its meaning, then repeat the dry run.                                      |
| Consent required, access denied, or redirect URI error   | Verify the client ID, tenant ID, the desktop platform redirect URI `http://localhost`, and the delegated permissions in step 5. If your organisation blocks app registration or consent, send IT the request above.                                                                |
| Signed in to the wrong mailbox                           | Enter the primary Outlook email address in `OUTLOOK_ADDRESS` and select that account in the browser. Refresh the dry run after changing the sender. Shared mailbox or alias sending is outside this version’s sign-in workflow.                                                    |
| Outlook throttling or attachment rejected                | If the log shows HTTP 429, wait the indicated time before approving another batch. For PDFs at or above 3 MB, grant delegated Mail.ReadWrite as described in step 5 or export a smaller candidate-facing PDF and rerun the review. The package accepts PDFs up to 15 MB.           |
| Review changed, daily cap reached, or opt-out file error | Regenerate and reread the review after editing the JD, PDF or signature. The cap resets at midnight UTC. Restore the opt-out CSV and fix the indicated row before sending.                                                                                                         |
| Permission error or interrupted send                     | Close Excel, Word or any program locking the output. Use one running instance and a writable local folder. Reopen the CSV after rerunning. Check any `uncertain` rows in Outlook Sent Items before following up.                                                                   |
