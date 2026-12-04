"""Send reviewed messages from the recruiter's own Outlook / Microsoft 365 mailbox."""

import base64
import hashlib
import os
import sys
from pathlib import Path
import re
from contextlib import contextmanager
from urllib.parse import quote, urlparse
from uuid import UUID

import httpx

GRAPH = "https://graph.microsoft.com/v1.0"
# Large attachments use a resumable upload to an Outlook draft.
LARGE_PDF = 3_000_000
CHUNK = 10 * 320 * 1024


class MailboxSetupError(RuntimeError):
    """No message has been submitted when initial sign-in or verification fails."""


def graph_error(response):
    try:
        code = response.json()["error"]["code"]
    except (ValueError, KeyError, TypeError):
        code = ""
    code = re.sub(r"[^A-Za-z0-9_.-]", "", str(code))[:100]
    text = f"Microsoft Graph HTTP {response.status_code} {code}".strip()
    if response.status_code == 429:
        wait = response.headers.get("Retry-After", "")
        if wait.isdigit():
            text += f". Wait at least {wait} seconds before approving another batch"
    return text


def expect(response, status):
    if response.status_code != status:
        raise RuntimeError(graph_error(response))
    return response


@contextmanager
def open_mailbox(cfg, pdf):
    """Reuse the sending account’s Windows-encrypted cache when available."""
    try:
        from msal import PublicClientApplication
        client_id = str(UUID(cfg.get("MS_CLIENT_ID", "")))
        tenant = cfg.get("MS_TENANT_ID", "").strip().lower()
        if tenant not in ("common", "consumers", "organizations"):
            tenant = str(UUID(tenant))
    except ImportError:
        raise MailboxSetupError("Install the updated requirements.txt to enable Microsoft sign-in.") from None
    except ValueError:
        raise MailboxSetupError("Set MS_CLIENT_ID and MS_TENANT_ID in .env. See step 5 in START_HERE.md.") from None
    scopes = ["User.Read", "Mail.Send"]
    if pdf and len(pdf) >= LARGE_PDF:
        scopes.append("Mail.ReadWrite")
    with httpx.Client(timeout=60) as http:
        try:
            options = {}
            result = None
            if sys.platform == "win32":
                from msal_extensions import PersistedTokenCache, build_encrypted_persistence
                folder = Path(os.environ["LOCALAPPDATA"]) / "RecruitingEmailAgent"
                folder.mkdir(exist_ok=True)
                key = hashlib.sha256(f"{client_id}|{tenant}|{cfg['OUTLOOK_ADDRESS']}".encode()).hexdigest()
                options["token_cache"] = PersistedTokenCache(build_encrypted_persistence(str(folder / (key + ".bin"))))
            app = PublicClientApplication(client_id, authority="https://login.microsoftonline.com/" + tenant, **options)
            cached = app.get_accounts() if options else []
            # This cache belongs to one configured sender. Clear ambiguous cached identities.
            if len(cached) == 1:
                result = app.acquire_token_silent(scopes, account=cached[0])
            elif cached:
                for account in cached:
                    app.remove_account(account)
            if not result or "access_token" not in result:
                result = app.acquire_token_interactive(scopes=scopes, login_hint=cfg["OUTLOOK_ADDRESS"])
            if "access_token" not in result:
                raise ValueError("Microsoft sign-in was cancelled or denied. Check your app registration and permissions.")
            token = result["access_token"]
            profile = expect(http.get(GRAPH + "/me", params={"$select": "mail,userPrincipalName"},
                                      headers={"Authorization": "Bearer " + token}), 200).json()
            primary = (profile.get("mail") or profile.get("userPrincipalName") or "").strip().casefold()
            if primary != cfg["OUTLOOK_ADDRESS"].casefold():
                if options:
                    for account in app.get_accounts():
                        app.remove_account(account)
                raise ValueError(f"Signed in as {primary or 'an unknown account'}. Choose {cfg['OUTLOOK_ADDRESS']} for this batch.")
            accounts = app.get_accounts()
            # Restrict all subsequent token refreshes to the verified account.
            if len(accounts) != 1:
                if options:
                    for account in accounts:
                        app.remove_account(account)
                raise ValueError("Could not identify one Microsoft account. Run again and select the sending mailbox.")
        except Exception as exc:
            raise MailboxSetupError(f"Outlook sign-in or mailbox check failed. {exc}") from None
        yield OutlookMailbox(http, app, accounts[0], scopes, cfg["REPLY_TO"])


class OutlookMailbox:
    def __init__(self, http, app, account, scopes, reply_to):
        self.http = http
        self.app = app
        self.account = account
        self.scopes = scopes
        self.reply_to = reply_to

    def headers(self):
        result = self.app.acquire_token_silent(self.scopes, account=self.account)
        if not result or "access_token" not in result:
            raise RuntimeError("Microsoft sign-in expired. Rerun and approve the next batch.")
        return {"Authorization": "Bearer " + result["access_token"]}

    def upload_pdf(self, draft, pdf, headers):
        session = expect(self.http.post(draft + "/attachments/createUploadSession", headers=headers,
                         json={"AttachmentItem": {"attachmentType": "file", "name": "job_description.pdf",
                                                  "size": len(pdf), "contentType": "application/pdf"}}), 201)
        upload_url = session.json()["uploadUrl"]
        if urlparse(upload_url).scheme != "https":
            raise RuntimeError("Microsoft did not supply a secure upload URL.")
        for start in range(0, len(pdf), CHUNK):
            end = min(start + CHUNK, len(pdf))
            chunk_headers = {"Content-Type": "application/octet-stream",
                             "Content-Range": f"bytes {start}-{end - 1}/{len(pdf)}"}
            try:
                # Graph supplies a temporary, preauthenticated URL. Send only file bytes.
                resp = self.http.put(upload_url, headers=chunk_headers, content=pdf[start:end])
            except httpx.HTTPError:
                raise RuntimeError("Outlook attachment upload was interrupted before sending.") from None
            expect(resp, 201 if end == len(pdf) else 200)

    @contextmanager
    def prepared(self, item, pdf, reference):
        headers = self.headers()
        message = {
            "subject": item["subject"],
            "body": {"contentType": "HTML" if "html" in item else "Text",
                     "content": item.get("html", item["body"])},
            "toRecipients": [{"emailAddress": {"address": item["email"]}}],
            "replyTo": [{"emailAddress": {"address": self.reply_to}}],
            "internetMessageHeaders": [{"name": "x-recruiting-reference", "value": reference}],
        }
        draft = None
        cleanup = True
        try:
            for name, data in item.get("inline_images", {}).items():
                message.setdefault("attachments", []).append({
                    "@odata.type": "#microsoft.graph.fileAttachment", "name": name,
                    "contentType": "image/png", "contentId": name, "isInline": True,
                    "contentBytes": base64.b64encode(data).decode("ascii"),
                })
            if pdf and len(pdf) >= LARGE_PDF:
                response = expect(self.http.post(GRAPH + "/me/messages", headers=headers, json=message), 201)
                draft = GRAPH + "/me/messages/" + quote(response.json()["id"], safe="")
                self.upload_pdf(draft, pdf, headers)
            elif pdf:
                message.setdefault("attachments", []).append({
                    "@odata.type": "#microsoft.graph.fileAttachment", "name": "job_description.pdf",
                    "contentType": "application/pdf", "contentBytes": base64.b64encode(pdf).decode("ascii"),
                })

            def submit():
                nonlocal cleanup
                cleanup = False
                try:
                    if draft:
                        response = self.http.post(draft + "/send", headers=headers)
                    else:
                        response = self.http.post(GRAPH + "/me/sendMail", headers=headers,
                                                  json={"message": message, "saveToSentItems": True})
                except httpx.TransportError:
                    return "uncertain", "Connection lost during Outlook submission. Check Sent Items."
                if response.status_code == 202:
                    return "sent", ""
                # Only explicit client-side rejections are eligible for a later approved retry.
                if 400 <= response.status_code < 500 and response.status_code != 408:
                    cleanup = True
                    return "failed", graph_error(response)
                return "uncertain", graph_error(response) + ". Check Sent Items before following up."
            yield submit
        finally:
            # Remove only this newly created unsent draft. Preserve it after an ambiguous send.
            if draft and cleanup:
                try:
                    response = self.http.delete(draft, headers=headers)
                    if response.status_code not in (204, 404):
                        print("Check Outlook Drafts for an unsent recruiting email.")
                except httpx.HTTPError:
                    print("Check Outlook Drafts for an unsent recruiting email.")
