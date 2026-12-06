"""Generate synthetic .eml and .msg sample emails for the email-unpack-attachments
pattern, plus the expected manifest the tests check the unpacker against.

One auto claim (CLM-2026-05101, invented people and values, no real PII) told
through emails that cover every case the unpacker must handle:

| File | Case |
|---|---|
| 01_fnol_with_attachments.eml | Plain body; PDF, Excel, audio, photo attachments |
| 02_fnol_with_attachments.msg | The same email as Outlook .msg |
| 03_forward_eml_in_eml.eml | Forwarded email as a message/rfc822 part |
| 04_msg_in_msg.msg | Embedded Outlook item |
| 05_msg_in_eml.eml | .msg attached to an .eml |
| 06_eml_in_msg.msg | .eml attached to a .msg |
| 07_three_level_chain.msg | .msg -> embedded .msg -> attached .eml -> PDF |
| 08_html_only.eml | HTML-only body with an inline signature image |
| 09_rtf_only.msg | RTF-only body (common in Outlook) |
| 10_inline_signature.msg | HTML body, inline signature image, real attachment |
| 11_reply_thread.eml | Reply with quoted history and In-Reply-To |
| 12_duplicate_attachment.eml | Attachment identical to a loose file |
| 13_encrypted.eml | S/MIME encrypted: kept, skipped with a reason |
| 14_odd_attachments.eml | Non-ASCII name, missing name, repeated name, .eml disguised as .dat |
| 15_spanish_latin1.eml | Spanish body in ISO-8859-1 |
| documents/police_report.pdf | Loose file; the canonical copy of the duplicates |

The expected manifest is declared next to each file below, by hand, so the
tests don't just compare the unpacker with itself.

Run (from repo root; macOS for the voicemail audio, which uses `say` + ffmpeg):
    uv run --with reportlab --with openpyxl --with pillow --with extract-msg \\
        python generators/generate_sample_emails.py

Outputs:
    email-unpack-attachments/sample_data/landing/...
    email-unpack-attachments/sample_data/expected_manifest.json
"""

from __future__ import annotations

import io
import json
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime, timezone
from email.message import EmailMessage
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from PIL import Image, ImageDraw
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

from msg_writer import MsgAttachment, MsgEmbedded, MsgMessage, MsgRecipient, msg_bytes  # noqa: E402

from _repo import REPO  # noqa: E402
OUT = REPO / "email-unpack-attachments" / "sample_data"
LANDING = OUT / "landing"

CLAIM = "CLM-2026-05101"
ADJ = ("Dana Whitlock", "dana.whitlock@summitridge-ins.example")
CLAIMANT = ("Marcus Okonjo", "marcus.okonjo@mailbox.example")
SHOP = ("Ridgeview Auto Body", "estimates@ridgeview-autobody.example")
SIU = ("Priya Raman", "priya.raman@summitridge-ins.example")
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _date(day: int, hour: int = 10) -> datetime:
    return datetime(2026, 3, day, hour, 0, tzinfo=timezone.utc)


# --------------------------------------------------------------------------- attachments


def make_pdf(title: str, lines: list[str]) -> bytes:
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=letter, invariant=1)
    c.setFont("Helvetica-Bold", 16)
    c.drawString(72, 720, title)
    c.setFont("Helvetica", 11)
    for i, line in enumerate(lines):
        c.drawString(72, 690 - 18 * i, line)
    c.showPage()
    c.save()
    return buf.getvalue()


def make_estimate_xlsx(supplement: bool = False) -> bytes:
    """A title block above the table: the 'data island' case for the Excel pattern."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Estimate"
    ws["A1"] = f"{'Supplement' if supplement else 'Repair'} Estimate - {CLAIM}"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = "Vehicle: 2023 Subaru Outback Premium"
    ws["A3"] = "Shop: Ridgeview Auto Body"
    rows = [("Line", "Description", "Hours", "Amount"),
            (1, "Rear bumper cover - replace", 2.5, 612.40),
            (2, "Tail lamp assembly, LH", 0.8, 389.15),
            (3, "Refinish rear bumper", 3.0, 405.00),
            (4, "Blend quarter panel", 1.5, 202.50)]
    if supplement:
        rows = [rows[0], (1, "Rear body panel - repair (hidden damage)", 4.0, 540.00)]
    for r, row in enumerate(rows, start=5):
        for c, v in enumerate(row, start=1):
            ws.cell(r, c, v)
    total_row = 5 + len(rows)
    ws.cell(total_row, 3, "Total")
    ws.cell(total_row, 4, f"=SUM(D6:D{total_row - 1})")
    wb.properties.creator = "synthetic"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def make_photo_jpg() -> bytes:
    img = Image.new("RGB", (320, 200), (180, 186, 196))
    d = ImageDraw.Draw(img)
    d.rectangle([40, 60, 280, 150], fill=(70, 90, 130))
    d.line([150, 60, 190, 150], fill=(20, 20, 20), width=4)
    d.text((48, 165), f"{CLAIM} rear bumper", fill=(0, 0, 0))
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=80)
    return buf.getvalue()


def make_signature_png() -> bytes:
    img = Image.new("RGB", (160, 40), (255, 255, 255))
    ImageDraw.Draw(img).text((6, 12), "Summit Ridge Casualty", fill=(20, 40, 90))
    buf = io.BytesIO()
    img.save(buf, "PNG")
    return buf.getvalue()


def make_voicemail_mp3() -> bytes:
    text = (f"Hi, this is Marcus Okonjo calling about claim {CLAIM}. I was rear-ended on March second "
            "on Route 9. The shop sent the estimate. Please call me back. Thanks.")
    if not (shutil.which("say") and shutil.which("ffmpeg")):
        sys.exit("needs macOS `say` and ffmpeg for the voicemail audio")
    with tempfile.TemporaryDirectory() as tmp:
        aiff, mp3 = Path(tmp) / "v.aiff", Path(tmp) / "v.mp3"
        # An explicit voice: `say` with the system default voice can write a near-empty file
        # (a few milliseconds) and still exit 0.
        subprocess.run(["say", "-v", "Daniel", "-o", str(aiff), text], check=True)
        subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-i", str(aiff), "-c:a", "libmp3lame",
                        "-q:a", "6", "-map_metadata", "-1", str(mp3)], check=True)
        secs = float(subprocess.run(["ffprobe", "-v", "error", "-show_entries", "format=duration", "-of", "csv=p=0",
                                     str(mp3)], check=True, capture_output=True, text=True).stdout)
        if secs < 1.0:
            sys.exit(f"voicemail rendered to {secs:.3f} s of audio; check the `say` voice")
        return mp3.read_bytes()


POLICE = make_pdf("Police Incident Report", [f"Claim reference: {CLAIM}", "Incident: rear-end collision, Route 9",
                                             "Date: 2026-03-02", "Officer: Sgt. L. Ferraro, badge 4471"])
ESTIMATE = make_estimate_xlsx()
PHOTO = make_photo_jpg()
SIGNATURE = make_signature_png()
VOICEMAIL = make_voicemail_mp3()

# --------------------------------------------------------------------------- builders


def eml(subject, sender, to, day, body=None, html=None, cc=None, message_id=None, in_reply_to=None,
        attachments=(), charset="utf-8") -> EmailMessage:
    m = EmailMessage()
    m["From"] = f"{sender[0]} <{sender[1]}>"
    m["To"] = ", ".join(f"{n} <{a}>" for n, a in to)
    if cc:
        m["Cc"] = ", ".join(f"{n} <{a}>" for n, a in cc)
    m["Subject"] = subject
    m["Date"] = _date(day).strftime("%a, %d %b %Y %H:%M:%S +0000")
    m["Message-ID"] = message_id or f"<{subject.lower().replace(' ', '.')[:40]}.{day}@summitridge-ins.example>"
    if in_reply_to:
        m["In-Reply-To"] = in_reply_to
        m["References"] = in_reply_to
    if body is not None:
        m.set_content(body, charset=charset)
    if html is not None:
        if body is None:
            m.set_content(html, subtype="html")
        else:
            m.add_alternative(html, subtype="html")
    for item in attachments:
        if isinstance(item, EmailMessage):
            m.add_attachment(item)
        else:
            name, data, mime = item
            maintype, subtype = mime.split("/", 1)
            m.add_attachment(data, maintype=maintype, subtype=subtype, filename=name)
    return m


def msg(subject, sender, to, day, body=None, html=None, rtf=None, cc=(), attachments=()) -> MsgMessage:
    return MsgMessage(
        subject=subject, sender_name=sender[0], sender_email=sender[1],
        recipients=[MsgRecipient(n, a) for n, a in to] + [MsgRecipient(n, a, "cc") for n, a in cc],
        date=_date(day), body=body, html=html, rtf=rtf, attachments=list(attachments),
        message_id=f"<{subject.lower().replace(' ', '.')[:40]}.{day}@summitridge-ins.example>",
    )


# --------------------------------------------------------------------------- expectations

FILES: dict[str, bytes] = {}
EXPECTED: dict[str, list[dict]] = {}
CANONICAL_POLICE = ("documents/police_report.pdf", "")


def row(member, route, ext, depth, skip=None, flags=(), dup_of=None):
    """One expected manifest row. ``dup_of`` is (root file, member path) of the canonical copy."""
    r = {"member_path": member, "route": route, "ext": ext, "depth": depth, "skip_reason": skip,
         "flags": sorted(flags)}
    if dup_of:
        r["duplicate_of"] = list(dup_of)
    return r


def email_rows(prefix, depth, ext, fmt_rows):
    """Rows for an email at ``prefix`` (empty for the root): itself, its body, then ``fmt_rows``."""
    p = f"{prefix}/" if prefix else ""
    return [row(prefix, "email", ext, depth), row(f"{p}body.txt", "text", "txt", depth + 1), *fmt_rows]


def add(rel: str, data: bytes, rows: list[dict]) -> None:
    FILES[rel] = data
    EXPECTED[rel] = rows


FNOL_BODY = (f"Hello Dana,\n\nI'm reporting a claim for the collision on March 2. Attached are the police "
             f"report, the shop's estimate, a photo of the damage, and the voicemail I left.\n\nPolicy: "
             f"SRC-AU-883120\nClaim: {CLAIM}\n\nThanks,\nMarcus")
FIRST_01 = "emails/01_fnol_with_attachments.eml"


def fnol_attachment_rows(prefix, canonical_root):
    p = f"{prefix}/" if prefix else ""
    first = canonical_root == FIRST_01 and prefix == ""
    dup = (lambda m: None) if first else (lambda m: (FIRST_01, f"attachments/{m}"))
    return [
        row(f"{p}attachments/police_report.pdf", "parse", "pdf", 1, dup_of=CANONICAL_POLICE),
        row(f"{p}attachments/repair_estimate.xlsx", "excel", "xlsx", 1, dup_of=dup("repair_estimate.xlsx")),
        row(f"{p}attachments/rear_bumper.jpg", "parse", "jpg", 1, dup_of=dup("rear_bumper.jpg")),
        row(f"{p}attachments/claimant_voicemail.mp3", "transcribe", "mp3", 1, dup_of=dup("claimant_voicemail.mp3")),
    ]


FNOL_ATTS = [("police_report.pdf", POLICE, "application/pdf"), ("repair_estimate.xlsx", ESTIMATE, XLSX_MIME),
             ("rear_bumper.jpg", PHOTO, "image/jpeg"), ("claimant_voicemail.mp3", VOICEMAIL, "audio/mpeg")]

# Loose file: the canonical copy of every police_report.pdf attachment.
add("documents/police_report.pdf", POLICE, [row("", "parse", "pdf", 0)])

# 01 / 02: the same FNOL as .eml and .msg
add(FIRST_01, eml(f"New claim {CLAIM} - rear-end collision", CLAIMANT, [ADJ], 3, body=FNOL_BODY,
                  attachments=FNOL_ATTS).as_bytes(),
    email_rows("", 0, "eml", fnol_attachment_rows("", FIRST_01)))
add("emails/02_fnol_with_attachments.msg",
    msg_bytes(msg(f"New claim {CLAIM} - rear-end collision", CLAIMANT, [ADJ], 3, body=FNOL_BODY,
                  attachments=[MsgAttachment(n, d, t) for n, d, t in FNOL_ATTS])),
    email_rows("", 0, "msg", fnol_attachment_rows("", "02")))

# 03: .eml forwarded inside .eml (message/rfc822 part)
SIU_REPORT = make_pdf("SIU Referral Note", [f"Claim: {CLAIM}", "Referral: routine review, prior loss on file"])
inner03 = eml("SIU referral note", SIU, [ADJ], 4, body="Dana, referral note attached.",
              attachments=[("siu_referral.pdf", SIU_REPORT, "application/pdf")])
add("emails/03_forward_eml_in_eml.eml",
    eml(f"FW: SIU referral note {CLAIM}", ADJ, [("Claims File", "claims-file@summitridge-ins.example")], 4,
        body="For the file.", attachments=[inner03]).as_bytes(),
    email_rows("", 0, "eml", email_rows("attachments/SIU referral note.eml", 1, "eml", [
        row("attachments/SIU referral note.eml/attachments/siu_referral.pdf", "parse", "pdf", 2)])))

# 04: embedded Outlook item (.msg in .msg)
RENTAL = make_pdf("Rental Agreement", [f"Claim: {CLAIM}", "Vehicle class: midsize", "Days authorized: 10"])
inner04 = msg("Rental authorization", ADJ, [CLAIMANT], 5, body="Rental approved for 10 days.",
              attachments=[MsgAttachment("rental_agreement.pdf", RENTAL, "application/pdf")])
add("emails/04_msg_in_msg.msg",
    msg_bytes(msg(f"FW: Rental authorization {CLAIM}", ADJ, [SIU], 5, body="FYI, rental below.",
                  attachments=[MsgEmbedded(inner04)])),
    email_rows("", 0, "msg", email_rows("attachments/Rental authorization.msg", 1, "msg", [
        row("attachments/Rental authorization.msg/attachments/rental_agreement.pdf", "parse", "pdf", 2)])))

# 05: .msg attached to an .eml
SUPPLEMENT = make_estimate_xlsx(supplement=True)
inner05 = msg("Supplement estimate", SHOP, [ADJ], 6, body="Supplement for hidden damage attached. On teardown we found the right front inner fender apron buckled and the headlamp mounting bracket cracked; neither was visible at the first inspection. The supplement adds the apron, bracket, two clips, and 3.2 hours of structural labor, plus a four-wheel alignment after the repair. Parts are on order with a three-day lead time, so the completion date moves to Friday. Photos of the teardown are in the shop portal under the claim number. Please review and approve the supplement so we can keep the repair on schedule; call me with any questions about the labor times or the parts pricing. Thanks, Front desk, Rapid Auto Body.",
              attachments=[MsgAttachment("supplement_estimate.xlsx", SUPPLEMENT, XLSX_MIME)])
add("emails/05_msg_in_eml.eml",
    eml(f"Supplement from shop {CLAIM}", ADJ, [SIU], 6, body="Shop's supplement, saved from Outlook.",
        attachments=[("Supplement estimate.msg", msg_bytes(inner05), "application/vnd.ms-outlook")]).as_bytes(),
    email_rows("", 0, "eml", email_rows("attachments/Supplement estimate.msg", 1, "msg", [
        row("attachments/Supplement estimate.msg/attachments/supplement_estimate.xlsx", "excel", "xlsx", 2)])))

# 06: .eml attached to a .msg
MEDICAL = make_pdf("Urgent Care Visit Summary", ["Patient: M. Okonjo", "Complaint: neck strain", "Follow-up: 2 weeks"])
inner06 = eml("Medical records", CLAIMANT, [ADJ], 7, body="Here are my urgent care records.",
              attachments=[("urgent_care_summary.pdf", MEDICAL, "application/pdf")])
add("emails/06_eml_in_msg.msg",
    msg_bytes(msg(f"FW: Medical records {CLAIM}", ADJ, [SIU], 7, body="Claimant's records attached.",
                  attachments=[MsgAttachment("Medical records.eml", inner06.as_bytes(), "message/rfc822")])),
    email_rows("", 0, "msg", email_rows("attachments/Medical records.eml", 1, "eml", [
        row("attachments/Medical records.eml/attachments/urgent_care_summary.pdf", "parse", "pdf", 2)])))

# 07: three levels, crossing formats: .msg -> .msg -> .eml -> PDF
SUBRO = make_pdf("Subrogation Demand", [f"Claim: {CLAIM}", "Demand amount: $1,609.05", "Adverse carrier: Keystone Mutual"])
lvl2 = eml("Subrogation demand", ADJ, [("Keystone Mutual", "claims@keystone-mutual.example")], 8,
           body="Demand package attached.", attachments=[("subrogation_demand.pdf", SUBRO, "application/pdf")])
lvl1 = msg("Subro sent", ADJ, [SIU], 8, rtf=r"{\rtf1\ansi\ansicpg1252\fromtext \deff0{\fonttbl{\f0\fswiss Arial;}}"
           r"\pard\plain Demand went out today; copy attached.\par}",
           attachments=[MsgAttachment("Subrogation demand.eml", lvl2.as_bytes(), "message/rfc822")])
L1 = "attachments/Subro sent.msg"
L2 = f"{L1}/attachments/Subrogation demand.eml"
add("emails/07_three_level_chain.msg",
    msg_bytes(msg(f"FW: Subro sent {CLAIM}", SIU, [("Claims File", "claims-file@summitridge-ins.example")], 9,
                  body="Filing the subro chain.", attachments=[MsgEmbedded(lvl1)])),
    email_rows("", 0, "msg", email_rows(L1, 1, "msg", email_rows(L2, 2, "eml", [
        row(f"{L2}/attachments/subrogation_demand.pdf", "parse", "pdf", 3)]))))

# 08: HTML-only body with an inline signature image (cid:)
m08 = eml(f"Inspection scheduled {CLAIM}", ADJ, [CLAIMANT], 10,
          html="<html><body><p>Hi Marcus,</p><p>Your inspection is set for <b>March 12, 9:00 AM</b>.</p>"
               "<p>Dana<br><img src='cid:sig08' alt='Summit Ridge Casualty'></p></body></html>")
m08.get_body(preferencelist=("html",)).add_related(SIGNATURE, maintype="image", subtype="png", cid="<sig08>",
                                                   filename="signature.png", disposition="inline")
add("emails/08_html_only.eml", m08.as_bytes(), email_rows("", 0, "eml", [
    row("attachments/signature.png", "parse", "png", 1, flags=["inline_image"])]))

# 09: RTF-only body
add("emails/09_rtf_only.msg",
    msg_bytes(msg(f"Coverage confirmation {CLAIM}", ADJ, [CLAIMANT], 11,
                  rtf=r"{\rtf1\ansi\ansicpg1252\fromtext \deff0{\fonttbl{\f0\fswiss Arial;}}\pard\plain "
                      r"Collision coverage confirmed. Deductible: \'24500.\par Claim: " + CLAIM + r"\par}",
                  attachments=[MsgAttachment("coverage_letter.pdf",
                                             make_pdf("Coverage Letter", ["Collision coverage confirmed", "Deductible: $500"]),
                                             "application/pdf")])),
    email_rows("", 0, "msg", [row("attachments/coverage_letter.pdf", "parse", "pdf", 1)]))

# 10: inline signature + a real attachment, in .msg
PAYMENT = make_pdf("Payment Notice", [f"Claim: {CLAIM}", "Payee: Ridgeview Auto Body", "Amount: $1,109.05"])
add("emails/10_inline_signature.msg",
    msg_bytes(msg(f"Payment issued {CLAIM}", ADJ, [SHOP], 12,
                  html="<p>Payment notice attached.</p><p>Dana<br><img src='cid:sig10'></p>",
                  attachments=[MsgAttachment("signature.png", SIGNATURE, "image/png", content_id="sig10", inline=True),
                               MsgAttachment("payment_notice.pdf", PAYMENT, "application/pdf")])),
    email_rows("", 0, "msg", [
        row("attachments/signature.png", "parse", "png", 1, flags=["inline_image"],
            dup_of=("emails/08_html_only.eml", "attachments/signature.png")),
        row("attachments/payment_notice.pdf", "parse", "pdf", 1)]))

# 11: reply with quoted history
add("emails/11_reply_thread.eml",
    eml(f"RE: Inspection scheduled {CLAIM}", CLAIMANT, [ADJ], 11,
        body=("That works, see you then.\n\nMarcus\n\n"
              "On Tue, Mar 10, 2026 at 10:00 AM Dana Whitlock <dana.whitlock@summitridge-ins.example> wrote:\n"
              "> Hi Marcus,\n> Your inspection is set for March 12, 9:00 AM.\n> Dana"),
        in_reply_to="<inspection.scheduled.clm-2026-05101.10@summitridge-ins.example>").as_bytes(),
    email_rows("", 0, "eml", []))

# 12: attachment identical to the loose file
add("emails/12_duplicate_attachment.eml",
    eml(f"Police report again {CLAIM}", CLAIMANT, [ADJ], 13, body="Resending the police report.",
        attachments=[("Police Report (copy).pdf", POLICE, "application/pdf")]).as_bytes(),
    email_rows("", 0, "eml", [row("attachments/Police Report (copy).pdf", "parse", "pdf", 1, dup_of=CANONICAL_POLICE)]))

# 13: S/MIME encrypted
m13 = EmailMessage()
m13["From"], m13["To"] = f"{SIU[0]} <{SIU[1]}>", f"{ADJ[0]} <{ADJ[1]}>"
m13["Subject"], m13["Date"] = f"Confidential: SIU findings {CLAIM}", "Sat, 14 Mar 2026 10:00:00 +0000"
m13.set_content(b"0\x80\x06\x09*\x86H\x86\xf7\r\x01\x07\x03opaque-ciphertext", maintype="application",
                subtype="pkcs7-mime", params={"smime-type": "enveloped-data"}, filename="smime.p7m")
add("emails/13_encrypted.eml", m13.as_bytes(), [row("", "email", "eml", 0, skip="encrypted")])

# 14: odd attachment names, and an .eml disguised as .dat
m14 = eml(f"Documents from claimant {CLAIM}", CLAIMANT, [ADJ], 15, body="Sending a few more documents.")
TOW = make_pdf("Towing Invoice", ["Ridgeview Towing", "Amount: $185.00"])
m14.add_attachment(TOW, maintype="application", subtype="pdf", filename="Abschleppkosten_für_Schaden.pdf")
m14.add_attachment(make_pdf("Scan", ["Driver license (redacted)"]), maintype="application", subtype="pdf")  # no name
m14.add_attachment(make_pdf("Receipt 1", ["Parking: $12.00"]), maintype="application", subtype="pdf", filename="receipt.pdf")
m14.add_attachment(make_pdf("Receipt 2", ["Tolls: $6.50"]), maintype="application", subtype="pdf", filename="receipt.pdf")
disguised = eml("Witness statement", ("Lena Ferraro", "lena.f@mailbox.example"), [CLAIMANT], 14,
                body="I saw the other car hit Marcus from behind at the light.")
m14.add_attachment(disguised.as_bytes(), maintype="application", subtype="octet-stream", filename="witness.dat")
add("emails/14_odd_attachments.eml", m14.as_bytes(), email_rows("", 0, "eml", [
    row("attachments/Abschleppkosten_für_Schaden.pdf", "parse", "pdf", 1),
    row("attachments/attachment-2", "parse", "pdf", 1),
    row("attachments/receipt.pdf", "parse", "pdf", 1),
    row("attachments/receipt-2.pdf", "parse", "pdf", 1),
    *email_rows("attachments/witness.dat", 1, "eml", []),
]))

# 15: Spanish body, ISO-8859-1
add("emails/15_spanish_latin1.eml",
    eml(f"Consulta sobre el reclamo {CLAIM}", ("Lucía Hernández", "lucia.h@correo.example"), [ADJ], 16,
        body="Buenos días:\n\nSoy la pasajera del vehículo. ¿Necesitan mi declaración? Adjunto mi información.\n\nGracias,\nLucía",
        charset="iso-8859-1").as_bytes(),
    email_rows("", 0, "eml", []))


def main() -> None:
    if LANDING.exists():
        shutil.rmtree(LANDING)
    for rel, data in FILES.items():
        dest = LANDING / rel
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_bytes(data)
    (OUT / "expected_manifest.json").write_text(json.dumps(EXPECTED, indent=2, ensure_ascii=False) + "\n")
    print(f"wrote {len(FILES)} files to {LANDING.relative_to(REPO)} and expected_manifest.json "
          f"({sum(len(v) for v in EXPECTED.values())} expected rows)")


if __name__ == "__main__":
    main()
