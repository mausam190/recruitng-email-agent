"""Render the reviewed message and the Outlook signature from the same plain text."""

from hashlib import sha256
from html import escape
from pathlib import Path

ROOT = Path(__file__).resolve().parent
IMAGES = ("kti-logo.png", "kti-badges.png")
TITLE = "Sr. Talent Acquisition Specialist – Healthcare Recruitment"
PHONE = "726 246 0902"
STREET = "2901 Wilcrest Dr, Ste 515"
CITY = "Houston, TX 77042"
SITES = ("www.ktihealth.com", "www.knittechinc.com")
PLEDGE = "KTI Health is an America250 Pledge Supporter."
NOTICE = "Confidentiality notice: If you received this email in error, please notify me and delete it."
OPT_OUT = "Not interested? Reply 'stop' and I won't contact you again"
# Bump when changing the layout or pitch so older approved drafts get a new preview.
EDITION = 1


def kti(cfg):
    return " ".join(cfg["COMPANY"].casefold().split()) == "kti health"


def images(cfg):
    """Read only the two bundled PNGs. Their hashes bind the approval to these images."""
    return {name: (ROOT / name).read_bytes() for name in IMAGES} if kti(cfg) else {}


def layout_identity(cfg):
    return (EDITION, {name: sha256(data).hexdigest() for name, data in images(cfg).items()})


def signature_text(cfg):
    lines = ["Best,", cfg["RECRUITER_NAME"], cfg["COMPANY"]]
    if kti(cfg):
        lines.extend([TITLE, PHONE, cfg["REPLY_TO"], STREET + ", " + CITY, *SITES, PLEDGE, NOTICE])
    else:
        lines.append(cfg["REPLY_TO"])
    return "\n".join(lines)


def link(url, label):
    return (f'<a href="{escape(url, quote=True)}" style="color:#173e76;text-decoration:underline" '
            f'target="_blank" rel="noopener noreferrer">{escape(label)}</a>')


def signature_html(cfg, image_prefix):
    name, company, reply = (escape(cfg["RECRUITER_NAME"]), escape(cfg["COMPANY"]), cfg["REPLY_TO"])
    email = link("mailto:" + reply, reply)
    if not kti(cfg):
        return f'<p>Best,</p><p><strong>{name}</strong><br>{company}<br>{email}</p>'
    sites = "<br>".join(link("https://" + site + "/", site) for site in SITES)
    tel = link("tel:+17262460902", PHONE)
    # Tables and inline styles are supported by desktop Outlook. Details are real
    # text so recipients can read and copy them even if their mail client hides images.
    return f"""
<p style="margin:16px 0 10px">Best,</p>
<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse">
<tr><td valign="top" style="padding:3px 12px 0 0">
<img src="{image_prefix}kti-logo.png" width="80" height="55" alt="KTI Health" style="display:block;border:0">
</td><td valign="top" style="border-left:2px solid #efa31a;padding:0 0 0 12px;font:13px/19px Arial,sans-serif;color:#172e51">
<strong style="font:bold 19px Georgia,serif;color:#112a55">{name}</strong><br>
<span style="color:#945900">{TITLE}</span><br>{company}<br>{tel}<br>{email}<br>
{STREET}<br>{CITY}<br>{sites}</td></tr></table>
<p style="margin:12px 0 3px;font:italic 12px Georgia,serif;color:#172e51">{PLEDGE}</p>
<img src="{image_prefix}kti-badges.png" width="168" height="55" alt="SDVOSB, VetHUB and Freedom 250" style="display:block;border:0">
<p style="margin:10px 0 12px;font:11px/15px Arial,sans-serif;color:#465866">{NOTICE}</p>"""


def email_html(body, cfg, *, preview=False):
    """Escape all candidate and JD text before adding our own fixed HTML markup."""
    footer = signature_text(cfg) + "\n\n" + OPT_OUT
    message, boundary, end = body.rpartition("\n\n" + footer)
    if not boundary or end:
        raise ValueError("The signature changed. Preview the email again before sending.")
    parts = ['<div style="font:15px/1.45 Arial,sans-serif;color:#192c3c">']
    for block in message.split("\n\n"):
        lines = block.splitlines()
        if lines and all(line.startswith("- ") for line in lines):
            bullets = "".join("<li>" + escape(line[2:]) + "</li>" for line in lines)
            parts.append('<ul style="margin:0 0 12px;padding-left:24px">' + bullets + "</ul>")
        else:
            content = "<br>".join(escape(line) for line in lines)
            booking = cfg.get("BOOKING_LINK", "")
            if booking and block.endswith(" " + booking):
                content = content[:-len(escape(booking))] + link(booking, booking)
            parts.append('<p style="margin:0 0 12px">' + content + "</p>")
    parts.append(signature_html(cfg, "signature/" if preview else "cid:"))
    parts.append(f'<p style="font:12px/17px Arial,sans-serif;color:#374955">{escape(OPT_OUT)}</p></div>')
    return "".join(parts)
